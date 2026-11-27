"""Phase 2 — Parser.

Transforme un PDF de décision CSC en structure `Decision` exploitable
(métadonnées, sections d'opinion, paragraphes numérotés).

Stratégie (la mise en page CSC est un gabarit stable) :

1. **Métadonnées** (titre, citation) — depuis la page de couverture. L'en-tête
   est sur deux colonnes (titre/citation à gauche, dates/dossier à droite) ;
   on isole la colonne de gauche par position horizontale (x0) car la citation
   peut être coupée par la colonne de droite (« R. c. Wolfe, 2024 » … « CSC 34 »).

2. **Structure des opinions** — depuis le bloc « REASONS FOR JUDGMENT / MOTIFS »
   sous le CORAM. Ce bloc liste, pour chaque opinion, son type, son auteur et sa
   *plage de paragraphes* (« paras. 1 to 92 » / « par. 93 à 144 »). Il est aussi
   sur deux colonnes (libellé à gauche, auteur à droite) — séparation par x0.
   C'est la source de vérité pour découper en sections (plus fiable que de
   détecter les en-têtes dans le corps).

3. **Paragraphes** — marqueurs « [N] » en début de ligne, séquentiels à partir
   de [1] (ce qui écarte les années entre crochets « [2017] » des citations).
   Chaque paragraphe est rattaché à une section selon sa plage.
"""

from __future__ import annotations

import io
import re
from collections import Counter
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

import pdfplumber

from models import Decision, Paragraph, Section, SectionType, TextBlock, TextRun

# Seuils de séparation des colonnes (coordonnée x0, en points).
_HEADER_COL_SPLIT = 310   # en-tête p.1 : colonne de droite (dates/dossier) ~325
_OPINION_COL_SPLIT = 160  # bloc d'opinions : colonne auteur ~177

# Plage « (paras. 1 to 92) » / « (par. 93 à 144) », ou paragraphe unique
# « (para. 1) » (jugement d'un seul paragraphe, souvent rendu oralement : 20846).
_PARA_RANGE = re.compile(
    r"\(par(?:as|a)?\.?\s*(\d+)\s*(?:(?:to|à|–|-)\s*(\d+)\s*)?\)", re.IGNORECASE
)
_CITATION = re.compile(r"\b(\d{4})\s+(SCC|CSC)\s+(\d+)\b")
# Ligne de marqueur de paragraphe « [N] … » (ancrée en début de ligne).
_LINE_MARKER = re.compile(r"^\s*\[(\d+)\]\s?")
# Patron de sous-titre du plan CSC : « II. … », « A. … », « (1) … »,
# « (a) … », « (i) … ». Même police/taille/marge que le corps — c'est le
# patron + la position (juste avant un [N]) qui les identifient.
# Patron de sous-titre numéroté. La parenthèse ouvrante est **optionnelle** :
# l'anglais écrit « (a) … » / « (1) … » mais le français « a) … » / « (1) … ».
_HEADING = re.compile(
    r"^\s*(?:[IVXL]+\.|[A-Z]\.|\(?\d+\)|\(?[a-z]\)|\(?[ivxl]+\))\s+\S"
)

# Queue du document, après le dernier paragraphe : dispositif (« Appeal
# dismissed… », « Pourvoi accueilli… », « Judgment accordingly. ») puis liste des
# procureurs (« Solicitors for the appellant: … », « Procureurs de l'intimée : … »).
# Repérage **structurel**, ligne à ligne (voir `_tail_start`) : chacun ouvre un
# alinéa (retrait de 1re ligne après une fin de phrase) ; les procureurs forment
# une suite d'alinéas qui court jusqu'à la fin du document ; le dispositif est
# l'alinéa juste avant. Les motifs ne sont testés **qu'en début d'alinéa** — jamais
# n'importe où dans le texte (« the Court of Appeal dismissed… », « le Procureur
# général… » au fil de la prose ne coupent donc rien).
_COUNSEL_START = re.compile(
    r"^\s*(?:Solicitors?|Procureur(?:e|es|s)?|Counsel|Avocat(?:e|es|s)?)\b"
)
_DISPOSITION_START = re.compile(
    r"^\s*(?:Appeals?|Pourvois?|Cross-appeals?|Appels?\s+incidents?|Judgment|"
    r"Jugement|Motions?|Requêtes?|Applications?|Demandes?|References?|Renvois?|"
    r"Questions?|Orders?|Ordonnances?)\b"
)
_BLOCK_PREV_END = re.compile(r"[.:;]\s*$")
_LABEL_KEYWORD = re.compile(
    r"\b(REASONS|MOTIFS|JUDGMENT|JUGEMENT|DISSENTING|DISSENT|CONCURRING|"
    r"DISSIDENT|DISSIDENCE|CONCORDANT|JOINT|CONJOINT)\b",
    re.IGNORECASE,
)
_BODY_LABELS = re.compile(r"^(BETWEEN|AND BETWEEN|ENTRE|ET ENTRE|- and -|- et -)\b")
# Séparateurs dans la liste des parties (entre deux groupes de parties).
# Le colon est optionnel : « AND BETWEEN: » ou « AND BETWEEN ».
_PARTIES_SEP = re.compile(
    r"^(?:between|and\s+between|entre|et\s+entre|et|and|-\s*and\s*-|-\s*et\s*-)\s*:?\s*$",
    re.IGNORECASE,
)
# Mots de rôle des parties (1re occurrence dans un groupe). Singulier et pluriel.
_ROLE_WORDS = re.compile(
    r"^(?:Appellants?|Respondents?|Interveners?|Intervenors?|Applicants?|Petitioners?"
    r"|Appelante?s?|Intim[ée]e?s?|Intervenant[e]?s?|Demandeurs?|Demanderesses?"
    r"|Requ[eé]rant[e]?s?|Cross-Appellants?|Mis en cause|Mise en cause)"
    r"(?:[/\s].*)?$",
    re.IGNORECASE,
)
# Labels du numéro de dossier (colonne droite). « DOCKET: » en anglais,
# « DOSSIER : » en français.
# « DOCKETS: 40095, 40447 » / « DOSSIERS : … » : pourvois joints (20315).
_DOCKET_RE = re.compile(
    r"(?:CASE\s+NUMBER|DOCKETS?|DOSSIERS?)\s*:?\s*(\d+(?:\s*,\s*\d+)*)", re.IGNORECASE
)

# --- Détection du retrait (« texte en retrait » : citations en bloc, listes) ---
# La mise en page CSC place le corps au ras de la marge (x0 ≈ 90) et indente les
# citations en bloc / extraits législatifs à ~148 (offset +58) et les listes
# imbriquées à ~162 (+72). On classe chaque ligne en niveau de retrait via
# l'écart à la marge de base (calculée par document, voir _extract_paragraphs).
_INDENT_L2 = 64  # offset (pts) au-delà duquel : niveau 2 (~162, liste imbriquée)
_INDENT_L1 = 34  # offset au-delà duquel : niveau 1 (~148, citation en bloc)
_INDENT_LIST = 16  # offset minimal pour qu'une **ligne à puce** compte comme L1
# Surcroît d'interligne (pts) — par rapport à l'interligne propre du bloc — au-delà
# duquel on ouvre un nouvel alinéa dans un retrait. Relatif (et non absolu) car
# l'interligne varie : ~2 pt dans une citation (un alinéa saute à ~14), ~16 pt
# dans une liste du corps à interligne double (aucun saut anormal entre lignes).
_GAP_PARA = 7.0
# Puce / numéro de liste en début de ligne (extrait législatif ou énumération) :
# « (4) », « (a) », « (iv) », « a) », « i) », « 1. », « 570 (1) », « 320.24(4) ».
# Sert à ouvrir un bloc à chaque item ; volontairement étroit (pas de simple
# nombre « 27 octobre » qui débuterait une ligne de continuation d'une source).
_LIST_ITEM = re.compile(
    r"^\s*(?:"
    r"\(\d{1,3}\)"            # (4) (12)
    r"|\([a-z]{1,2}\)"        # (a) (bb)
    r"|\([ivxlcdm]+\)"        # (iv)
    r"|[a-z]\)"               # a) b)   (style français : parenthèse seule)
    r"|[ivxlcdm]+\)"          # i) ii)
    r"|\d{1,3}\."             # 1. 2.   (énumération, ex. l'image)
    r"|\d[\d.]*\s*\(\d{1,3}\)"  # 570 (1), 320.24(4)
    r")\s"
)
# Une puce n'ouvre un bloc que si la ligne précédente **termine** un item
# (« ; », « . », « : »…) : distingue un vrai item « b) … » (précédé de « … ; »)
# d'un fragment « (3) ou 320.15(2) » qui poursuit « … 320.14(2) ou ».
_LIST_PREV_END = re.compile(r"[.;:!?»”’)\]]\s*$|—\s*$")

# Détection citations/guillemets (heuristique, pour formatage distinct).
_QUOTE_CHARS = ("«", "»", "“", "”", "[TRANSLATION]", "[TRADUCTION]")
_CITATION_HINT = re.compile(
    r"\b\d{4}\s+(?:SCC|CSC)\s+\d+\b"  # citation neutre
    r"|\[\d{4}\]\s*\d*\s*(?:S\.?C\.?R\.?|R\.?C\.?S\.?)"  # recueils
    r"|\bpara(?:s)?\.\s*\d+|\bpar\.\s*\d+",  # renvois
)


@dataclass
class _Opinion:
    type: SectionType
    author: str
    start: int
    end: int


# --------------------------------------------------------------------------- #
# Utilitaires de mise en page
# --------------------------------------------------------------------------- #
# Deux mots de la même ligne séparés de moins de `_GLUE_GAP` pt sont des glyphes
# **accolés** : pdfplumber les coupe seulement parce que la police change
# (« *Charter* » italique + « . » romain, « ( » + « *Ford* »). Mesuré sur 21777 et
# 20546 : ces écarts valent ≤ 0,6 pt, une vraie espace ≥ 1,7 pt (vallée vide entre
# les deux). Sans cette règle, « *Charter* . », « ( *Ford* » dans le texte rendu.
_GLUE_GAP = 1.0


def _glued(prev: Optional[dict], w: dict) -> bool:
    """`w` suit `prev` sans espace dans le PDF (même ligne, glyphes accolés)."""
    if prev is None or any(k not in w or k not in prev for k in ("top", "x0", "x1")):
        return False
    return (
        abs(w["top"] - prev["top"]) <= 3.0
        and w["x0"] >= prev["x0"]
        and w["x0"] - prev["x1"] < _GLUE_GAP
    )


def _join_words(ws: List[dict]) -> str:
    """Texte de mots d'une ligne, une espace seulement là où le PDF en a une."""
    out = ""
    prev = None
    for w in ws:
        if out and not _glued(prev, w):
            out += " "
        out += w["text"]
        prev = w
    return out


def _lines(words: List[dict], tol: float = 3.0) -> List[dict]:
    """Regroupe les mots en lignes (par coordonnée `top`), triées par x0."""
    rows: List[dict] = []
    for w in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if rows and abs(w["top"] - rows[-1]["top"]) <= tol:
            rows[-1]["words"].append(w)
        else:
            rows.append({"top": w["top"], "words": [w]})
    for r in rows:
        r["words"].sort(key=lambda w: w["x0"])
        r["text"] = _join_words(r["words"])
    return rows


def _col_text(row: dict, split: float, side: str) -> str:
    """Texte d'une ligne du côté gauche ('left') ou droit ('right') de `split`."""
    if side == "left":
        ws = [w for w in row["words"] if w["x0"] < split]
    else:
        ws = [w for w in row["words"] if w["x0"] >= split]
    return _join_words(ws)


# --------------------------------------------------------------------------- #
# 1. Métadonnées
# --------------------------------------------------------------------------- #
# Libellés de la colonne droite de la couverture (dates, dossier).
_RIGHT_LABELS = {"APPEAL", "APPEALS", "JUDGMENT", "DOCKET", "APPEL", "APPELS", "JUGEMENT", "DOSSIER"}


def _header_split(page) -> float:
    """Abscisse de séparation des deux colonnes de l'en-tête de couverture.

    ≈ 310 en général, mais la colonne droite commence parfois plus à gauche
    (x0 307 au 20939, où « JUDGMENT » passait alors à gauche et cassait la
    citation « 2025 / SCC 13 » coupée sur deux lignes) : on prend le x0 du
    1er libellé de droite (« APPEAL HEARD », « JUDGMENT », « DOCKET »…)."""
    xs = [
        w["x0"]
        for w in page.extract_words()
        if w["text"].rstrip(":") in _RIGHT_LABELS and w["x0"] > 250 and w["top"] < 400
    ]
    return min(xs) - 1 if xs else _HEADER_COL_SPLIT


def _parse_header(page) -> tuple[str, str]:
    """Extrait (titre, citation neutre) depuis la couverture."""
    split = _header_split(page)
    left_parts: List[str] = []
    for row in _lines(page.extract_words()):
        if _BODY_LABELS.match(row["text"]):
            break
        left_parts.append(_col_text(row, split, "left"))
    blob = re.sub(r"\s+", " ", " ".join(left_parts)).strip()

    label_m = re.search(r"(CITATION|R[ÉE]F[ÉE]RENCE)\s*:", blob)
    # Sans libellé « CITATION: / RÉFÉRENCE : » en page 1, ce n'est pas la
    # couverture d'un jugement : c'est le PDF du Recueil (S.C.R./R.C.S., bilingue,
    # lignes anglaises et françaises entrelacées), que le site sert une fois la
    # décision publiée. Pas de référence → le contrôle de format le refuse.
    cite_m = _CITATION.search(blob) if label_m else None
    citation = (
        f"{cite_m.group(1)} {cite_m.group(2)} {cite_m.group(3)}" if cite_m else ""
    )

    start = label_m.end() if label_m else 0
    end = cite_m.start() if cite_m else len(blob)
    title = blob[start:end].strip().rstrip(",").strip()
    return title, citation


def _cover_right_text(page) -> str:
    """Texte de la colonne droite de la couverture (dates/dossier), recadré.

    On recadre car le label sur deux lignes (« JUGEMENT RENDU ») serait sinon
    entrelacé par `extract_text()` global."""
    crop = page.crop((_header_split(page), 230, page.width, 480))
    return re.sub(r"[ \t]+", " ", crop.extract_text() or "")


def _find_cover_date(text: str, label: str) -> str:
    """Date suivant un libellé ; `re.S` car elle chevauche le saut de ligne."""
    m = re.search(label + r"\s*:?\s*(.+?\d{4})", text, re.S)
    return re.sub(r"\s+", " ", m.group(1)).strip() if m else ""


_HELD = re.compile(
    r"(?:Held|Arrêt)\s*(?:\([^)]*\))?\s*:\s*.{1,400}?\.(?=\s+[A-ZÀ-Ü]|\s*$)", re.S
)


def _extract_held(pages) -> str:
    """Mention « Held (…): … » / « Arrêt (…) : … » (1re phrase = dispositif)."""
    # Jusqu'à la page 12 : un long sommaire repousse « Held » en page 9 (20554).
    full = "\n".join((p.extract_text() or "") for p in pages[1:12])
    m = _HELD.search(full)
    return re.sub(r"\s+", " ", m.group(0)).strip() if m else ""


def _is_italic(word: dict) -> bool:
    return "Italic" in (word.get("fontname") or "")


def _extract_appeal_and_catchwords(pages) -> tuple[str, str]:
    """(« ON APPEAL FROM … », mots-clés) depuis le sommaire.

    Ancre = « ON APPEAL FROM » / « EN APPEL DE » (mot APPEAL/APPEL en capitales).
    La mention d'appel = mots **non italiques** jusqu'au 1er italique ; les
    mots-clés = le **bloc italique** qui suit (le sommaire en prose qui suit est
    en romain → frontière nette)."""
    words: List[dict] = []
    for pg in pages[2:10]:
        words += pg.extract_words(extra_attrs=["fontname"])

    anchor = next(
        (i for i, w in enumerate(words) if w["text"] in ("APPEAL", "APPEL")), None
    )
    if anchor is None:
        return "", ""

    i = max(0, anchor - 1)  # inclure « ON » / « EN »
    appeal: List[dict] = []
    while i < len(words) and not _is_italic(words[i]):
        appeal.append(words[i])
        i += 1

    catch: List[dict] = []
    while i < len(words):
        w = words[i]
        if _is_italic(w):
            catch.append(w)
        elif re.search(r"[A-Za-zÀ-ÿ]{2,}", w["text"]):
            break  # 1er mot de prose (romain) → fin des mots-clés
        else:
            catch.append(w)  # ponctuation entre fragments italiques
        i += 1

    appeal_from = re.sub(r"\s+", " ", _join_words(appeal)).strip()
    catchwords = re.sub(r"\s+", " ", _join_words(catch)).strip()
    return appeal_from, catchwords


def _extract_parties(page) -> List[Tuple[str, str]]:
    """(nom, rôle) des parties depuis la zone BETWEEN/ENTRE → CORAM.

    Stratégie : dans les PDF CSC, les lignes dates/dossier sont toujours au-dessus
    de BETWEEN (y chronologique) ; après BETWEEN on peut donc utiliser le texte
    complet de la ligne sans risque de mélange avec la colonne droite.

    Regroupement par séparateurs (« and »/« et »/« and between »…) ; dans chaque
    groupe, le **premier** mot-clé de rôle (_ROLE_WORDS) clôt le nom — tout ce
    qui suit (ex. « TRADUCTION FRANÇAISE OFFICIELLE ») est ignoré."""
    rows = _lines(page.extract_words())
    raw: List[str] = []
    in_parties = False
    for r in rows:
        if not in_parties:
            if _BODY_LABELS.match(r["text"]):
                in_parties = True
            continue
        if "CORAM" in r["text"]:
            break
        text = re.sub(r"\s+", " ", r["text"]).strip()
        if text:
            raw.append(text)

    if not raw:
        return []

    # Regrouper par séparateurs ; chaque groupe = une partie.
    groups: List[List[str]] = []
    cur: List[str] = []
    for text in raw:
        if _PARTIES_SEP.match(text):
            if cur:
                groups.append(cur)
            cur = []
        else:
            cur.append(text)
    if cur:
        groups.append(cur)

    # Le 1er mot-clé de rôle clôt le nom ; le reste du groupe est ignoré.
    parties: List[Tuple[str, str]] = []
    for group in groups:
        if not group:
            continue
        role_idx = next((i for i, t in enumerate(group) if _ROLE_WORDS.match(t)), -1)
        if role_idx >= 0:
            name = re.sub(r"(?<=[^\W\d_]-) (?=\w)", "", " ".join(group[:role_idx])).strip()
            role = group[role_idx].strip()
        else:
            name = " ".join(group).strip()
            role = ""
        if name:
            parties.append((name, role))
    return parties


def _extract_docket(right_text: str) -> str:
    """Numéro de dossier depuis le texte de la colonne droite de la couverture."""
    m = _DOCKET_RE.search(right_text)
    return re.sub(r"\s*,\s*", ", ", m.group(1)) if m else ""


# --------------------------------------------------------------------------- #
# 2. Structure des opinions
# --------------------------------------------------------------------------- #
def _classify(label: str) -> SectionType:
    L = label.upper()
    dissent = "DISSID" in L or "DISSENT" in L
    concur = "CONCORD" in L or "CONCURR" in L
    if dissent:
        return SectionType.DISSENT
    if concur:
        return SectionType.CONCURRING
    return SectionType.MAJORITY


def _clean_author(author: str) -> str:
    a = _PARA_RANGE.sub("", author)
    a = re.sub(r"\b\d+\)", "", a)  # fragments de plage ayant débordé (« 144) »)
    a = re.sub(r"\s+", " ", a).strip()
    # « JUGEMENT LU PAR : La juge Côté » : le « : » du libellé tombe parfois dans
    # la colonne auteur (jugement oral, 20696).
    return a.lstrip(": ").strip()


def _find_coram_page(pages) -> Optional[int]:
    """Index de la page portant le CORAM (parmi les 5 premières), ou None."""
    for i, p in enumerate(pages[:5]):
        if "CORAM" in (p.extract_text() or ""):
            return i
    return None


# Nombre maximal de pages, après celle du CORAM, sur lesquelles la liste des
# motifs peut se poursuivre (garde-fou si la ligne « NOTE » manque).
_OPINION_BLOCK_MAX_PAGES = 3


def _opinion_block_rows(pages, coram_idx: int) -> List[dict]:
    """Lignes du bloc CORAM → « NOTE », **à cheval sur plusieurs pages**.

    La liste des motifs déborde de la page du CORAM quand le banc est long ou
    qu'il y a plusieurs opinions (2025 CSC 27, item 21150 : « DISSENTING
    REASONS: Jamal J. … (paras. 144 to 297) » est en haut de la page 2, avant la
    ligne « NOTE: »). Lire la seule page du CORAM perdait silencieusement toute
    opinion listée après le saut de page.

    Fin du bloc : la ligne « NOTE » (avertissement de révision) ou une note
    « * ». Si elle manque, on ne poursuit sur la page suivante que si celle-ci
    **commence** par la suite de la liste (libellé d'opinion ou plage de
    paragraphes) — sinon on s'arrête au bas de la page courante."""
    rows: List[dict] = []
    last = min(len(pages), coram_idx + 1 + _OPINION_BLOCK_MAX_PAGES)
    for pi in range(coram_idx, last):
        page_rows = _lines(pages[pi].extract_words())
        if pi > coram_idx:
            first = page_rows[0]["text"] if page_rows else ""
            if not (
                first.startswith("NOTE")
                or _LABEL_KEYWORD.search(first)
                or _PARA_RANGE.search(first)
                or re.match(r"^\(?par", first, re.IGNORECASE)
            ):
                break
        for r in page_rows:
            if r["text"].startswith("NOTE") or r["text"].startswith("*"):
                return rows
            rows.append(r)
    return rows


def _parse_opinions(pages) -> Tuple[List[_Opinion], List[str]]:
    """Retourne (opinions, coram) : liste des opinions structurées et texte brut du CORAM.

    Le CORAM est capturé depuis la ligne « CORAM: … » et ses éventuelles lignes
    de continuation (avant le 1er label d'opinion). Le bloc est lu jusqu'à la
    ligne « NOTE », y compris sur les pages suivantes (`_opinion_block_rows`)."""
    coram_idx = _find_coram_page(pages)
    if coram_idx is None:
        return [], []

    rows = _opinion_block_rows(pages, coram_idx)
    # Région du bloc : entre la ligne CORAM et la ligne NOTE/note de bas (*).
    block: List[dict] = []
    seen_coram = False
    coram_raw: List[str] = []
    for r in rows:
        if not seen_coram:
            if "CORAM" in r["text"]:
                seen_coram = True
                # Texte des juges sur la ligne CORAM elle-même (après le label).
                after = re.sub(r"^.*?CORAM\s*:", "", r["text"], flags=re.IGNORECASE).strip()
                if after:
                    coram_raw.append(after)
            continue
        block.append(r)

    opinions: List[_Opinion] = []
    cur: Optional[dict] = None
    for r in block:
        label = _col_text(r, _OPINION_COL_SPLIT, "left")
        author = _col_text(r, _OPINION_COL_SPLIT, "right")
        if cur is None:
            if not _LABEL_KEYWORD.search(label):
                # Débordement du CORAM : lignes de juges supplémentaires.
                line = r["text"].strip()
                if line:
                    coram_raw.append(line)
                continue
            cur = {"label": [label], "author": [author], "full": [r["text"]]}
        else:
            cur["label"].append(label)
            cur["author"].append(author)
            cur["full"].append(r["text"])

        m = _PARA_RANGE.search(" ".join(cur["full"]))
        if m:
            opinions.append(
                _Opinion(
                    type=_classify(" ".join(cur["label"])),
                    author=_clean_author(" ".join(cur["author"])),
                    start=int(m.group(1)),
                    end=int(m.group(2) or m.group(1)),
                )
            )
            cur = None

    coram_text = re.sub(r"\s+", " ", " ".join(coram_raw)).strip()
    coram = [coram_text] if coram_text else []
    return opinions, coram


# --------------------------------------------------------------------------- #
# 3. Paragraphes
# --------------------------------------------------------------------------- #
# Type de la sortie de _extract_paragraphs : n -> (blocs, titres, candidats).
_ParaData = "tuple[List[TextBlock], List[str], List[str]]"


def _word_style(word: dict) -> tuple[bool, bool]:
    """(italique, gras) d'après le nom de police (ex. TimesNewRomanPS-ItalicMT)."""
    f = (word.get("fontname") or "").lower()
    return ("italic" in f or "oblique" in f), ("bold" in f)


# Notes de bas de page : le corps (et les citations) est en 12 pt, le texte des
# notes en 10 pt (son numéro en 6,5 pt), l'appel dans le corps est un chiffre en
# 8 pt. Une ligne dont tous les mots sont sous `_NOTE_MAX_SIZE` est une ligne de note.
_NOTE_MAX_SIZE = 11.0
_CALL_MAX_SIZE = 9.5


def _is_note_line(words: List[dict]) -> bool:
    return bool(words) and max(w.get("size", 12.0) for w in words) < _NOTE_MAX_SIZE


def _is_call(word: dict) -> bool:
    """Appel de note : chiffres seuls, en petit corps, dans une ligne du corps."""
    return word.get("size", 12.0) < _CALL_MAX_SIZE and word["text"].isdigit()


def _line_runs(words: List[dict]) -> List[TextRun]:
    """Fragments stylés d'une ligne ; chaque mot porte une espace finale, sauf un
    appel de note, collé au mot qui le précède (« century.² »)."""
    runs: List[TextRun] = []
    prev = None
    for w in words:
        italic, bold = _word_style(w)
        glued, prev = _glued(prev, w), w
        if glued and runs:
            runs[-1].text = runs[-1].text.rstrip()  # « *Charter*. » : glyphes accolés
        if _is_call(w) and runs:
            runs[-1].text = runs[-1].text.rstrip()
            runs.append(TextRun(w["text"] + " ", italic, bold, superscript=True))
            continue
        if w.get("glue") and runs:
            runs[-1].text = runs[-1].text.rstrip()  # « »)¹, » : pas d'espace avant
        token = w["text"] + " "
        if runs and runs[-1].italic == italic and runs[-1].bold == bold and not runs[-1].superscript:
            runs[-1].text += token
        else:
            runs.append(TextRun(token, italic, bold))
    return runs


# Mot coupé au trait d'union en fin de ligne (« decision- / maker », « c. C- / 47 ») :
# on recolle sans espace. Lettre ou chiffre avant le trait (pas un tiret isolé).
_LINE_END_HYPHEN = re.compile(r"[^\W_]-$")


def _join_lines(lines: List[List[dict]]) -> List[TextRun]:
    """Runs de plusieurs lignes ; pas d'espace après un trait d'union de fin de ligne
    (sinon « decision- maker », et « R.S.C. 1985, c. C- 47 » n'était pas lié)."""
    runs: List[TextRun] = []
    for i, words in enumerate(lines):
        runs.extend(_line_runs(words))
        if i + 1 < len(lines) and words and _LINE_END_HYPHEN.search(words[-1]["text"]) and runs:
            runs[-1].text = runs[-1].text.rstrip()
    return runs


def _normalize_runs(runs: List[TextRun]) -> List[TextRun]:
    """Espaces simples, fusion des fragments voisins de même style, bords nettoyés."""
    out: List[TextRun] = []
    for r in runs:
        t = re.sub(r"\s+", " ", r.text)
        if not t:
            continue
        if (
            out
            and out[-1].italic == r.italic
            and out[-1].bold == r.bold
            and out[-1].superscript == r.superscript
        ):
            out[-1].text += t
        else:
            out.append(TextRun(t, r.italic, r.bold, r.superscript))
    if out:
        out[0].text = out[0].text.lstrip()
        out[-1].text = out[-1].text.rstrip()
    return [r for r in out if r.text]


def _runs_text(runs: List[TextRun]) -> str:
    return "".join(r.text for r in runs)


def _block_starts(lines: List[tuple], baseline: float) -> List[int]:
    """Index des lignes qui **ouvrent un alinéa** : retrait de 1re ligne (x0 au
    niveau d'une citation, ~148) juste après une ligne finissant par « . : ; »."""
    out = []
    for k in range(1, len(lines)):
        text, words = lines[k]
        if (
            words
            and words[0]["x0"] - baseline >= _INDENT_L1
            and _BLOCK_PREV_END.search(lines[k - 1][0].rstrip())
        ):
            out.append(k)
    return out


def _tail_start(lines: List[tuple], baseline: float) -> int:
    """Index de la 1re ligne de la **queue** du document dans le dernier segment
    (dispositif + procureurs), ou `len(lines)` s'il n'y en a pas.

    Procureurs = la plus longue suite **finale** d'alinéas commençant par
    « Solicitor(s) / Procureur(e)(s) / Counsel / Avocat(e)(s) » (ils courent
    jusqu'à la fin du document). Dispositif = l'alinéa **juste avant**, s'il
    commence par un mot de dispositif (`_DISPOSITION_START`). Sans procureurs,
    rien n'est coupé : mieux vaut garder un dispositif que perdre du texte."""
    starts = _block_starts(lines, baseline)
    counsel = None
    for idx in range(len(starts) - 1, -1, -1):
        if _COUNSEL_START.match(lines[starts[idx]][0]):
            counsel = idx
        else:
            break
    if counsel is None:
        return len(lines)
    first = starts[counsel]
    # Dispositif : l'alinéa (≤ 3 lignes) juste au-dessus, en retrait de 1re ligne.
    # Sa ligne précédente ne finit pas toujours une phrase (titre « APPENDIX »
    # d'une annexe en image, 20315) : on ne l'exige donc pas ici.
    for j in range(first - 1, max(0, first - 4), -1):
        words = lines[j][1]
        if words and words[0]["x0"] - baseline >= _INDENT_L1:
            return j if _DISPOSITION_START.match(lines[j][0]) else first
    return first


# Fin de phrase, deux formes :
#   • « .?! » + guillemets fermants éventuels (« threshold. », « Act? », « … 393). ») ;
#   • une parenthèse/crochet fermant précédé d'un caractère **autre que « . »**
#     (« … p. 154) », « … (2022 QCCA 185) », « … [par. 4] » = fin de citation).
# On exclut ainsi « … JJ.A.) » / « … para. 38.] » (« .) » / « .] » = abréviation
# dans une parenthèse, débordement de titre) qui ne sont PAS des fins de phrase.
# ⚠️ Cette 2e branche capte aussi une **référence de sous-alinéa** terminant la
# ligne (« … Section 24(1) ») qui n'est PAS une fin de phrase : on la retranche
# via `_SUBSECTION_END` / `_ends_sentence` — et NON en interdisant le chiffre
# avant « ) », ce qui casserait les vraies fins de citation « … p. 154) » /
# « … (2022 QCCA 185) » / « … [par. 4] » (très fréquentes en fin de paragraphe).
_SENT_END = re.compile(r"[.?!][\"'”’»]*$|[^.\s][)\]][\"'”’»]*$")
# Référence législative « numéro(sous-numéro) » terminant la ligne, SANS
# ponctuation finale : « s. 24(1) », « par. 320.24(4) », « Section 52(1) ». Sa
# signature : la parenthèse interne s'ouvre **juste après un chiffre** (« 24(1) »),
# au contraire d'une citation finale « (2022 QCCA 185) » / « [par. 4] » (espace ou
# lettre avant le nombre). Une telle référence nue n'est jamais une fin de phrase :
# soit un retour-ligne au fil d'une phrase (« … au sens du par. 24(1) lorsque… »),
# soit le **débordement d'un sous-titre** (« … Under Section 24(1) », ¶200 du
# 20546). Une phrase qui se clôt après une référence garde son point
# (« … du par. 24(1). ») → captée par la 1re branche de `_SENT_END`.
_SUBSECTION_END = re.compile(r"\d\(\d+\)$")
_COLON_END = re.compile(r":\s*$")
# Note éditoriale entre crochets **complète sur la ligne** qui clôt une citation
# en bloc : « … fades away. [Emphasis in original; p. 719.] », « [Je souligne.] ».
# C'est une fin de phrase, contrairement à un « .] » isolé (débordement de titre,
# « … para. 38.] », dont le « [ » est sur une ligne précédente). Sans cela la
# frontière remontait au « : » d'introduction de la citation (20694 ¶67).
_BRACKET_NOTE_END = re.compile(r"\[[^\[\]]*[.!?]\]\s*$")
# Ligne d'**attribution d'une opinion** : entièrement en CAPITALES, finissant par
# « — » (« LA JUGE MOREAU — », « MARTIN J. — », « THE COURT — »). L'absence de
# minuscule la distingue des nombreuses lignes de prose, de sommaire (mots-clés)
# ou de procureurs qui finissent aussi par un tiret cadratin (« … Négligence
# criminelle — », « … the Act — », « … Ministère de la Justice — »).
_LEAD_IN_AUTHOR = re.compile(r"^(?=[^a-zà-ÿ]*[A-ZÀ-Þ])[^a-zà-ÿ]*—\s*$")
_BARE_MARK = re.compile(r"\[\d+\]")


def _ends_sentence(text: str) -> bool:
    """Vrai si `text` finit une phrase.

    `_SENT_END` en capte les deux formes ; on retranche la **référence de
    sous-alinéa nue en fin de ligne** (« … s. 24(1) »), qui n'en est pas une
    (voir `_SUBSECTION_END`) — sinon `_find_boundary` plaçait la frontière sur
    le débordement d'un sous-titre (« … Under Section 24(1) ») et le tronquait."""
    t = text.rstrip()
    if _BRACKET_NOTE_END.search(t):
        return True
    return bool(_SENT_END.search(t)) and not _SUBSECTION_END.search(t)


def _find_boundary(lines: List[tuple]) -> Optional[int]:
    """Index de la dernière ligne de **prose** (fin de phrase ou « : »).

    Les lignes au **préfixe de plan** sont ignorées : un titre peut finir par
    « ? » (« A. … de la Loi? ») sans être une fin de prose. Le débordement d'un
    titre finissant par « .) » (« … JJ.A.) ») n'est pas non plus une frontière —
    `_SENT_END` l'écarte (« .) » ≠ fin de phrase, contrairement à « ). ») ; de
    même un débordement finissant par une **référence de sous-alinéa**
    (« … Section 24(1) ») est écarté par `_ends_sentence`. Tout ce qui suit la
    frontière = le bloc de sous-titres.

    NB : on n'essaie PAS de « suivre » les débordements de titre ici. Une ligne
    de prose-citation commençant par une initiale (« J. P. J. Maingot, … »)
    matche `_HEADING` par accident ; la sauter est sans conséquence (elle ne
    finit pas une phrase), mais propager un état « titre en cours » avalerait la
    vraie fin de phrase suivante."""
    boundary = None
    for i, (text, _w) in enumerate(lines):
        if _HEADING.match(text):
            continue
        t = text.rstrip()
        if _ends_sentence(t) or _COLON_END.search(t):
            boundary = i
    return boundary


def _strip_lead_in(block: List[tuple]) -> List[tuple]:
    """Retire le lead-in d'opinion (jusqu'à la dernière ligne d'auteur « — »)."""
    start = 0
    for i in range(len(block)):
        # Ligne d'auteur seulement (capitales, ou casse mixte après « … by ») —
        # pas n'importe quelle ligne finissant par « — » : un sous-titre peut
        # finir ainsi (« (3) L’article 718.201 : mauvais traitements … — / vulnérabilité… »,
        # 21699 ¶230) et sa 1re ligne était alors retirée avec le « lead-in ».
        if _is_author_line(block, i):
            start = i + 1
    return block[start:]


# Mots-outils qui restent en minuscule dans un titre anglais en « Title Case »
# (articles, conjonctions de coordination, prépositions courtes, « v. » des
# intitulés). Leur minuscule ne compte donc PAS comme de la prose.
_TITLE_STOP = frozenset(
    "a an and as at but by for from in into nor of on onto or per the to up "
    "upon v vs via with".split()
)


def _is_title_case(text: str) -> bool:
    """Le texte est-il un titre anglais en « Title Case » ?

    Vrai si le 1er mot est capitalisé et qu'AUCUN **mot de fond** n'est en
    minuscule (les mots-outils `_TITLE_STOP` peuvent l'être). Discrimine, parmi
    les lignes **pleine largeur**, un vrai titre non numéroté qui déborde
    (« The Exercise of Recognized Categories of Parliamentary Privilege Is
    Not… ») de la prose de citation ayant fui, qui est en **casse de phrase** et
    compte donc de nombreux mots de fond minuscules (« A state, it is said, is
    sovereign and it is not for the Courts… »).

    NB : les titres FR sont en casse de phrase → non reconnus ici ; ils sont soit
    numérotés (`_HEADING`), soit récupérés par la réconciliation bilingue depuis
    l'anglais (`_candidate_block`)."""
    first = True
    for tok in text.split():
        ch = next((c for c in tok if c.isalpha()), None)
        if ch is None:
            continue  # purement numérique/ponctuation (« 24(1) », « — »)
        if first:
            if not ch.isupper():
                return False  # un titre commence par une majuscule
            first = False
        elif ch.islower():
            word = tok.strip("(),.;:!?\"'“”‘’«»[]").lower()
            if word not in _TITLE_STOP:
                return False  # mot de fond en minuscule → prose, pas un titre
    return not first


def _is_heading_block(block: List[tuple]) -> bool:
    """Le bloc commence-t-il par un vrai sous-titre ?

    Un sous-titre commence soit par un **préfixe de plan**, soit (non numéroté)
    par une ligne commençant par une lettre qui est **soit courte**
    (« Charter Interpretation », « Definition »), **soit pleine largeur mais en
    Title Case** (titre non numéroté qui déborde, « The Exercise of Recognized
    Categories of Parliamentary Privilege Is Not / Subject to the Charter »). Un
    bloc cité qui a fui est rejeté : il commence par un caractère non alphabétique
    (note « [Nous soulignons.] », renvoi « (Voir… »), ou — pleine largeur — il est
    en **casse de phrase** et non en Title Case (« A state, it is said, is
    sovereign… »). Il reste alors dans le paragraphe précédent."""
    for text, words in _strip_lead_in(block):
        t = text.strip()
        if not t:
            continue
        if _HEADING.match(text):
            return True
        return t[:1].isalpha() and (
            _line_x1(words) <= _FULL_WIDTH or _is_title_case(t)
        )
    return False


def _opinion_break_index(lines: List[tuple]) -> Optional[int]:
    """Index où **débute le matériel inter-opinions** dans un segment, ou None.

    Quand le dernier paragraphe d'une opinion est immédiatement suivi d'une autre
    opinion, son segment englobe (après sa prose) la mention d'attribution de
    l'opinion suivante, sa **table des matières imprimée** éventuelle, puis le 1er
    sous-titre de cette opinion. Repère le plus tôt de : la **ligne d'auteur en
    capitales finissant par « — »** (`_LEAD_IN_AUTHOR`) ou la **table des matières
    imprimée** (`_PRINTED_TOC`). Le préambule du lead-in (« Version française des
    motifs… ») est *au-dessus* de la ligne d'auteur ; il est récupéré par la
    recherche de frontière de prose dans `_block_split` (il ne finit pas une
    phrase, donc il tombe naturellement après la frontière)."""
    for i, (text, _w) in enumerate(lines):
        if _is_author_line(lines, i) or _PRINTED_TOC.search(text):
            return i
    return None


# Ligne d'auteur en casse mixte (« Côté J. — », 20977) : acceptée seulement si
# la ligne au-dessus finit le préambule (« … were delivered by », « … rendus par »).
_AUTHOR_ANY_CASE = re.compile(r"^[^\[\]]{2,60}?\s—\s*$")
_BY_END = re.compile(r"\b(?:by|par)\s*:?\s*$", re.IGNORECASE)


def _is_author_line(lines: List[tuple], k: int) -> bool:
    """La ligne k est-elle la ligne d'auteur d'une mention d'attribution ?"""
    t = lines[k][0].strip()
    if _LEAD_IN_AUTHOR.match(t):
        return True
    return k > 0 and bool(_AUTHOR_ANY_CASE.match(t)) and bool(_BY_END.search(lines[k - 1][0]))


_PREAMBLE_MAX = 4  # lignes max du préambule d'une mention d'attribution


def _opens_block(lines: List[tuple], k: int, baseline: float) -> bool:
    """La ligne k ouvre-t-elle un alinéa (retrait de 1re ligne après une fin de
    phrase) ? Ex. le préambule « The reasons of … were delivered by »."""
    words = lines[k][1]
    return (
        k > 0
        and bool(words)
        and words[0]["x0"] - baseline >= _INDENT_L1
        and bool(_BLOCK_PREV_END.search(lines[k - 1][0].rstrip()))
    )


def _preamble_start(lines: List[tuple], author: int, baseline: Optional[float]) -> Optional[int]:
    """Début du préambule d'une mention d'attribution dont la ligne d'auteur est
    à l'index `author` : l'alinéa juste au-dessus (au plus `_PREAMBLE_MAX`
    lignes), repéré par son retrait de 1re ligne. None si introuvable.

    Par structure et non par ponctuation : le préambule peut lui-même finir une
    ligne par un point (« The reasons of Wagner C.J. and Karakatsanis, O’Bonsawin
    and Moreau JJ. / were delivered by », 20723 ¶148) — la règle « remonter
    jusqu'à une ligne finissant par “.” » le coupait et laissait sa 1re ligne
    dans le paragraphe précédent."""
    if baseline is None:
        return None
    for k in range(author - 1, max(-1, author - 1 - _PREAMBLE_MAX), -1):
        if _LINE_MARKER.match(lines[k][0]):
            return None
        if _opens_block(lines, k, baseline):
            return k
    return None


def _block_split(lines: List[tuple], baseline: Optional[float] = None) -> tuple:
    """(prose, bloc-titre) d'un segment. Le bloc-titre = lignes après la
    frontière de prose, **si elles forment un vrai bloc de sous-titres**. Sinon
    tout reste en prose : frontière finissant par « : » (liste/citation
    énumérée), ou bloc cité ayant fui (`_is_heading_block`).

    Cas particulier (dernier ¶ d'une opinion suivi d'une autre) : si le segment
    contient le lead-in / la table des matières de l'opinion suivante
    (`_opinion_break_index`), la frontière de prose est cherchée **uniquement
    avant** ce point — sinon les entrées de la table imprimée (« par. 320.24(4) »,
    dont « 4) » ressemble à une fin de phrase) leurraient `_find_boundary` et tout
    le bloc inter-opinions restait collé à la prose. Tout ce qui suit la frontière
    (préambule + ligne d'auteur + table imprimée + 1er sous-titre de l'opinion
    suivante) part en `tail` ; `_split_into_headings` l'écarte ensuite via
    `_PRINTED_TOC` / `_strip_lead_in`."""
    brk = _opinion_break_index(lines)
    if brk is not None:
        pre = (
            _preamble_start(lines, brk, baseline)
            if _is_author_line(lines, brk)
            else None
        )
        if pre is not None:
            cut = pre
        else:
            b = _find_boundary(lines[:brk])
            cut = b + 1 if b is not None else brk
            cut = _peel_fragments(lines, cut, brk)
        return lines[:cut], lines[cut:]
    cut = _heading_tail_start(lines, baseline if baseline is not None else _body_baseline(lines))
    if cut >= len(lines):
        return lines, []
    return lines[:cut], lines[cut:]


# --- Sous-titres par la géométrie ----------------------------------------- #
# Mesuré sur le corpus : le corps est à interligne double (≈ 28 pt d'un haut de
# ligne au suivant), les citations en bloc et les sous-titres à interligne simple
# (≈ 14 pt), et un sous-titre est **isolé par des blancs** (≈ 50 pt au-dessus et
# au-dessous). La ponctuation de fin de ligne, elle, est un mauvais signal : un
# titre peut finir par « k) » ou « ). », une ligne de prose par « (1970) ».
# Écart (pt, haut de ligne à haut de ligne) au-delà duquel une ligne ouvre un bloc
# visuel : au-dessus de l'interligne du corps (27–28) ; deux titres consécutifs
# peuvent n'être séparés que de 38 pt (20723 FR ¶24 : « A. … / (1) … »).
_BLOCK_GAP = 34.0
_SINGLE_GAP = 20.0  # interligne maximal à l'intérieur d'un titre
_MAX_HEADING_LINES = 5
_PERIOD_END = re.compile(r"[.!][\"'”’»]*\s*$")
# Abréviation finale qui n'est pas une fin de phrase : « … Section 495 Cr. C. »,
# « … par. 495(3) C. cr. », « … J.A. », « … JJ. ».
_ABBREV_END = re.compile(r"(?:\b[A-Z]\.|\b(?:JJ|cr)\.)\s*$")
# Retrait d'une citation ou d'une énumération du corps (x0 ≈ 148+ pour une marge
# à 90) ; les titres en retrait suspendu restent en deçà (119, 137).
_QUOTE_INDENT = 52
_OPEN_QUOTES = "“«\"‘'"


# Préfixe de plan numérique « 1. », « 2. » (niveau le plus profond des plans CSC,
# « 1. Section 25 Affords Primacy… », 20353) — absent de `_HEADING`, où il
# confondrait les numéros de liste du corps.
_HEADING_NUM = re.compile(r"^\s*\d{1,2}\.\s+\S")


def _is_outline_start(text: str) -> bool:
    return bool(_HEADING.match(text) or _HEADING_NUM.match(text))


def _pos(words: List[dict]) -> tuple:
    return words[0].get("page", 0), words[0]["top"]


def _visual_starts(lines: List[tuple]) -> List[int]:
    """Index des lignes qui ouvrent un **bloc visuel** (blanc au-dessus).

    Même page : écart de haut de ligne ≥ `_BLOCK_GAP`. Changement de page :
    l'écart ne se mesure pas ; on ouvre un bloc si la ligne précédente finit
    une phrase (ou par « : »)."""
    out = [0] if lines else []
    for k in range(1, len(lines)):
        a, b = lines[k - 1][1], lines[k][1]
        if not a or not b:
            continue
        (pa, ta), (pb, tb) = _pos(a), _pos(b)
        if pa == pb:
            if tb - ta >= _BLOCK_GAP:
                out.append(k)
        elif (
            _ends_sentence(lines[k - 1][0].rstrip())
            or _COLON_END.search(lines[k - 1][0])
            or _is_outline_start(lines[k][0])
        ):
            # Une ligne au préfixe de plan en haut de page ouvre un nouveau titre
            # (« III. Judgments Below » en bas de page, « A. … » en haut de la
            # suivante : deux titres, 20276) ; sinon la ligne prolonge la
            # précédente (débordement d'un titre coupé par la page, 20554 ¶104).
            out.append(k)
    return out


def _single_spaced(block: List[tuple]) -> bool:
    for a, b in zip(block, block[1:]):
        (pa, ta), (pb, tb) = _pos(a[1]), _pos(b[1])
        if pa == pb and tb - ta > _SINGLE_GAP:
            return False
    return True


def _heading_like(block: List[tuple], baseline: float) -> bool:
    """Un bloc visuel est-il un sous-titre ?

    Géométrie d'abord : au plus `_MAX_HEADING_LINES` lignes à interligne simple.
    Puis le texte : préfixe de plan (« II. », « (a) », « b) ») — sauf un item de
    liste **en retrait** finissant par « . ; : , » (fin d'un extrait de loi) — ou,
    sans préfixe, un début alphabétique (ou guillemet ouvrant) sans point final,
    soit court au ras de la marge (« Definition »), soit en Title Case (titre
    anglais non numéroté qui déborde, « “Bad Faith” and “Abuse of Power” Are… »).
    Jamais un fragment de citation (« G. Boniface)). »)."""
    if not block or len(block) > _MAX_HEADING_LINES or not _single_spaced(block):
        return False
    text, words = block[0]
    t = text.strip()
    if not t or not words or _is_citation_fragment(t):
        return False
    offset = words[0]["x0"] - baseline
    indented = offset >= _INDENT_L1
    last = block[-1][0].rstrip()
    if _is_outline_start(text):
        # Item numéroté au retrait d'une citation : liste des questions en litige,
        # extrait de loi (« 3. Should this Court stay…? », « (d) to be presumed
        # innocent… ») — pas un titre du plan.
        return offset < _QUOTE_INDENT
    if not (t[:1].isalpha() or t[:1] in _OPEN_QUOTES):
        return False
    if _PERIOD_END.search(last) and not _ABBREV_END.search(last):
        return False  # prose qui reprend après une citation (« That is the rule. »)
    if t[:1].isalpha() and not indented and len(block) == 1 and _line_x1(words) <= _FULL_WIDTH:
        return True
    joined = " ".join(l[0].strip() for l in block).lstrip(_OPEN_QUOTES + " ")
    return _is_title_case(joined)


def _heading_tail_start(lines: List[tuple], baseline: float) -> int:
    """Début du bloc de sous-titres en fin de segment (= `len(lines)` si aucun).

    Suite **finale** de blocs visuels qui sont des sous-titres (`_heading_like`),
    jamais le 1er bloc (il porte le marqueur « [N] »). Si la ligne juste avant
    finit par « : », c'est une énumération du paragraphe, pas des titres."""
    starts = _visual_starts(lines)
    bounds = starts + [len(lines)]
    cut = len(lines)
    for bi in range(len(starts) - 1, 0, -1):
        block = lines[bounds[bi] : bounds[bi + 1]]
        # Préambule d'un jugement oral (« The following are the reasons delivered
        # orally by »), l'auteur ouvrant le ¶ suivant : il part avec la mention
        # d'attribution (`_extract_lead_ins`), pas dans la prose de ce ¶.
        oral = bi == len(starts) - 1 and _is_oral_preamble(block)
        if not (oral or _heading_like(block, baseline)):
            break
        cut = bounds[bi]
    if 0 < cut < len(lines) and _COLON_END.search(lines[cut - 1][0].rstrip()):
        return len(lines)
    return cut


def _is_oral_preamble(block: List[tuple]) -> bool:
    return bool(block) and len(block) <= _PREAMBLE_MAX and bool(_BY_END.search(block[-1][0]))


_FR_ENUM_REF = re.compile(r"(?<![(A-Za-zÀ-ÿ])[a-z]{1,4} ?\)")  # « 1l)1 », « 1 l )1 »


def _is_citation_fragment(text: str) -> bool:
    """Fin de citation ayant débordé sur sa propre ligne, pas un sous-titre.

    Signature **structurelle** : la ligne (préfixe de plan retiré) ferme plus de
    parenthèses qu'elle n'en ouvre — elle referme donc une parenthèse ouverte
    plus haut, dans la phrase du paragraphe (« G. Boniface)). », après « … at p.
    4103 (Hon. »). Un vrai sous-titre est équilibré, même s'il contient une
    référence (« (a) Dunmore (2001) », « A. Arbitrator’s Decision (2018), 294
    L.A.C. (4th) 341 (G. Misra) ») — l'ancien filtre « année entre parenthèses »
    les supprimait (mots perdus, 20398 ¶21, 20504 ¶17)."""
    m = _HEADING.match(text)
    body = text[m.end() - 1 :] if m else text  # `_HEADING` consomme le 1er car. du titre
    # Les renvois français à un alinéa n'ouvrent pas de parenthèse : « 259(1)a) »,
    # « l’al. a) » — on les retire avant de compter (sinon le vrai titre « (2)
    # L’alinéa 259(1)a) C. cr. ne limite pas… », 19979 ¶52, passait pour un fragment).
    body = _FR_ENUM_REF.sub("", body)
    return body.count(")") > body.count("(")


def _peel_fragments(lines: List[tuple], cut: int, limit: int) -> int:
    """Rend à la prose les fragments de citation en tête du bloc-titre.

    « G. Boniface)). » ressemble à un titre (préfixe « G. ») et `_find_boundary`
    l'ignore donc ; il finit pourtant la dernière phrase du paragraphe. Autrefois
    capté comme sous-titre puis **écarté** par le filtre de `_split_into_headings`
    (mots perdus, ¶79 du 20701) ; on le laisse désormais dans le paragraphe."""
    while cut < limit and _is_citation_fragment(lines[cut][0]):
        cut += 1
    return cut


_FULL_WIDTH = 490  # x1 au-delà duquel une ligne est « pleine » (donc déborde)
# Une opinion longue imprime sa propre table des matières (avec n° de page) entre
# le lead-in et son 1er paragraphe : ce n'est PAS un sous-titre à capter.
_PRINTED_TOC = re.compile(r"TABLE\s+(?:OF\s+CONTENTS|DES\s+MATIÈRES)", re.IGNORECASE)
# Année seule entre parenthèses → signature de citation (« (2023), 101 R. … »).
# « (2022 QCCA 185) » d'un vrai titre ne matche pas (chiffres après l'année).
_CITATION_YEAR = re.compile(r"\((?:19|20)\d{2}\)")


def _line_x1(words: List[dict]) -> float:
    return max((w["x1"] for w in words), default=0.0)


# N° de paragraphe d'une entrée de table imprimée : « … Overview 1 » ou « … [88] ».
_TOC_PAGE_NO = re.compile(r"\s+\[?\d+\]?\s*$")


def _norm(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def _skip_printed_toc(block: List[tuple]) -> List[tuple]:
    """Retire la table des matières imprimée d'un bloc-titre, garde ce qui suit.

    Les entrées de la table finissent par un numéro de paragraphe (« I. Overview
    1 ») ; le corps **reprend ensuite la 1re entrée** comme vrai sous-titre
    (« I. Overview », sans numéro) : la table finit juste avant cette reprise.
    Autrefois tout le bloc était écarté, et le 1er sous-titre de l'opinion avec
    lui (« I. Overview » / « I. Survol » du ¶93 du 20701). Reprise introuvable →
    aucun sous-titre (comportement antérieur ; le vérificateur le signalera)."""
    toc = next((i for i, (t, _w) in enumerate(block) if _PRINTED_TOC.search(t)), None)
    if toc is None:
        return block
    first = next(
        (i for i in range(toc + 1, len(block)) if _TOC_PAGE_NO.search(block[i][0])), None
    )
    if first is None:
        return []
    entry = _norm(_TOC_PAGE_NO.sub("", block[first][0]))
    for i in range(first + 1, len(block)):
        t = block[i][0]
        if not _TOC_PAGE_NO.search(t) and _norm(t) == entry:
            return block[i:]
    return []


def _split_into_headings(block: List[tuple], drop_fragments: bool = False) -> List[str]:
    """Regroupe un bloc-titre en sous-titres.

    Retire d'abord le lead-in d'opinion (jusqu'à la dernière ligne d'auteur
    finissant par « — »). Puis : un nouveau sous-titre commence à chaque ligne au
    préfixe de plan, ou à un titre **non numéroté** (« Charter Interpretation »,
    « Definition »). Une ligne sans préfixe ne **prolonge** le titre précédent
    que si celui-ci était **pleine largeur** (il a donc débordé) — sinon c'est un
    nouveau titre non numéroté. Cela distingue « a) Souveraineté… / parlementaire »
    (débordement) de « A. … Privilege / Definition » (deux titres)."""
    block = _strip_lead_in(block)
    # Table des matières imprimée de l'opinion → on n'en tire aucun sous-titre,
    # mais les vrais sous-titres qui la suivent (« I. Overview » avant [1]) sont
    # gardés : voir `_skip_printed_toc`.
    block = _skip_printed_toc(block)

    # Un sous-titre = un **bloc visuel** (lignes à interligne simple, isolées
    # par des blancs) : ses lignes de débordement lui restent attachées, et deux
    # titres consécutifs sont séparés par un blanc.
    headings: List[str] = []
    bounds = _visual_starts(block) + [len(block)]
    for a, b in zip(bounds, bounds[1:]):
        if b == len(block) and _is_oral_preamble(block[a:b]):
            continue  # préambule de jugement oral : c'est la mention d'attribution
        t = re.sub(r"\s+", " ", " ".join(text for text, _w in block[a:b])).strip()
        if t:
            headings.append(t)
    if not drop_fragments:
        # Sous-titres **confirmés** : on ne jette jamais rien (les fragments de
        # citation en tête de bloc ont déjà été rendus à la prose par
        # `_peel_fragments`) — un mot écarté ici serait perdu.
        return headings
    # Candidats (réconciliation seulement, ce sont des copies) : on écarte les
    # fragments de citation probables — parenthèses imbriquées (« … (G.
    # Boniface)). ») ou année entre parenthèses (« … (2023), 101 R. du B. can. »).
    return [h for h in headings if "))" not in h and not _CITATION_YEAR.search(h)]


def _indent_level(x0: float, baseline: float, is_list: bool) -> int:
    """Niveau de retrait d'une ligne d'après l'écart de son x0 à la marge.

    `is_list` (la ligne débute par une puce/numéro) abaisse le seuil : une
    énumération faiblement indentée compte quand même comme « en retrait »."""
    off = x0 - baseline
    if off >= _INDENT_L2:
        return 2
    if off >= _INDENT_L1:
        return 1
    if off >= _INDENT_LIST and is_list:
        return 1
    return 0


def _group_indent_blocks(lines: List[tuple], baseline: float) -> List[dict]:
    """Regroupe les lignes d'un paragraphe en blocs par niveau de retrait.

    Le **niveau de rendu** d'un bloc = niveau du x0 *minimal* de ses lignes :
    une ligne plus indentée (1er retrait d'un nouvel alinéa de citation, à ~162)
    est ainsi absorbée par le bloc dont le corps revient à ~148.

    Un nouveau bloc s'ouvre quand : (a) on franchit la frontière corps/retrait ;
    (b) un **saut vertical** marque un changement d'alinéa ; (c) une ligne en
    retrait débute par une **puce/numéro** (nouvel item de liste ou de citation)."""
    groups: List[dict] = []
    cur: Optional[dict] = None
    prev_bottom: Optional[float] = None
    prev_text = ""
    for text, words in lines:
        if not words:
            continue
        x0, top, bottom = words[0]["x0"], words[0]["top"], words[0]["bottom"]
        gap = (top - prev_bottom) if prev_bottom is not None else None
        is_list = bool(_LIST_ITEM.match(text))
        lvl = _indent_level(x0, baseline, is_list)
        if cur is None:
            boundary = True
        elif (cur["level"] >= 1) != (lvl >= 1):
            boundary = True  # (a) corps <-> retrait
        elif (
            lvl >= 1
            and cur["base_gap"] is not None
            and gap is not None
            and gap > cur["base_gap"] + _GAP_PARA
        ):
            # (b) nouvel alinéa *dans* un retrait : un saut nettement plus grand
            # que l'interligne propre du bloc. Comparaison **relative** (et non
            # absolue) car l'interligne varie : citations à interligne simple
            # (~2 pt, un alinéa saute à ~14), listes du corps à interligne double
            # (~16 pt partout — aucun saut anormal, donc aucune coupe parasite).
            boundary = True
        elif is_list and lvl >= 1 and _LIST_PREV_END.search(prev_text.rstrip()):
            # (c) nouvel item de liste/citation : puce précédée d'une fin d'item
            # (évite de couper un renvoi « (3) ou … » au fil d'une phrase).
            boundary = True
        else:
            boundary = False

        if boundary:
            cur = {"lines": [words], "min_x0": x0, "level": lvl, "base_gap": None}
            groups.append(cur)
        else:
            cur["lines"].append(words)
            if cur["base_gap"] is None and gap is not None and gap >= 0:
                cur["base_gap"] = gap  # 1er interligne intra-bloc = référence
            if x0 < cur["min_x0"]:  # le corps du bloc fixe son niveau de rendu
                cur["min_x0"] = x0
                cur["level"] = _indent_level(x0, baseline, False)
        prev_bottom = bottom
        prev_text = text
    return groups


def _lines_to_blocks(lines: List[tuple], baseline: float) -> List[TextBlock]:
    """Construit les blocs (prose + retraits) d'un paragraphe ; retire « [N] ».

    Le marqueur « [N] » est **conservé** pour le calcul du retrait (il est au ras
    de la marge, x0 ≈ baseline) : il ancre la 1re ligne au niveau 0 malgré le
    retrait de 1re ligne du texte (le texte est tabulé après le marqueur, à ~148,
    alors que les lignes de continuation reviennent à la marge). On ne retire le
    marqueur que des runs, juste avant de les normaliser."""
    blocks: List[TextBlock] = []
    for gi, grp in enumerate(_group_indent_blocks(lines, baseline)):
        lines = list(grp["lines"])
        if gi == 0 and lines and lines[0] and _BARE_MARK.fullmatch(lines[0][0]["text"]):
            lines[0] = lines[0][1:]  # retire le mot-marqueur « [N] »
        runs = _normalize_runs(_join_lines(lines))
        if runs:
            blocks.append(TextBlock(runs=runs, indent=grp["level"]))
    return blocks


def _candidate_block(lines: List[tuple]) -> List[tuple]:
    """Bloc-titre **permissif** en fin de segment (avant le marqueur suivant).

    Les blocs visuels finaux à interligne simple, sans test de texte (titres
    français en casse de phrase, non numérotés, que `_heading_like` refuse).
    N'est utilisé qu'en **réconciliation**, quand l'autre langue a un titre
    confirmé au même numéro (`aligner._reconcile_headings`)."""
    starts = _visual_starts(lines)
    bounds = starts + [len(lines)]
    cut = len(lines)
    for bi in range(len(starts) - 1, 0, -1):
        block = lines[bounds[bi] : bounds[bi + 1]]
        if (
            len(block) > _MAX_HEADING_LINES
            or not _single_spaced(block)
            or _is_citation_fragment(block[0][0])
            or _PERIOD_END.search(block[-1][0].rstrip())
        ):
            break
        cut = bounds[bi]
    if 0 < cut < len(lines) and _COLON_END.search(lines[cut - 1][0].rstrip()):
        return []
    return lines[cut:]


def _sized_words(page) -> List[dict]:
    """Mots (avec police) + `size` = corps maximal de leurs caractères.

    Pas `extra_attrs=["size"]` : il couperait les mots aux changements de corps,
    donc les petites capitales (« JAMAL J. — » → « J AMAL »). Un appel de note
    collé au mot (« century.2 », le « 2 » en 8 pt) en est détaché ici."""
    out: List[dict] = []
    for w in page.extract_words(extra_attrs=["fontname"], return_chars=True):
        chars = w.pop("chars")
        call = _call_span(chars)
        if call is None:
            w["size"] = max((c["size"] for c in chars), default=12.0)
            out.append(w)
            continue
        i, j = call
        for k, (a, b) in enumerate(((0, i), (i, j), (j, len(chars)))):
            if a == b:
                continue
            seg = chars[a:b]
            piece = dict(w, text="".join(c["text"] for c in seg), x0=seg[0]["x0"],
                         x1=seg[-1]["x1"], size=max(c["size"] for c in seg))
            if k == 2:
                piece["glue"] = True  # « »)1, » : la ponctuation suit l'appel sans espace
            out.append(piece)
    return out


def _call_span(chars: List[dict]) -> Optional[Tuple[int, int]]:
    """(début, fin) de l'appel de note collé à un mot, ou None.

    L'appel = la dernière suite de chiffres en petit corps (< `_CALL_MAX_SIZE`)
    précédée de caractères du corps (≥ `_NOTE_MAX_SIZE`). L'anglais le met en fin
    de mot (« century.2 ») ; le français **avant** la ponctuation (« »)1, »,
    « Loi 212. ») : on ne garde après l'appel que de la ponctuation."""
    for j in range(len(chars), 0, -1):
        tail = chars[j:]
        if any(c["text"].isalnum() for c in tail):
            return None  # du texte après : pas un appel (exposant d'unité, etc.)
        if chars[j - 1]["text"].isdigit() and chars[j - 1]["size"] < _CALL_MAX_SIZE:
            i = j - 1
            while i > 0 and chars[i - 1]["text"].isdigit() and chars[i - 1]["size"] < _CALL_MAX_SIZE:
                i -= 1
            if i > 0 and max(c["size"] for c in chars[:i]) >= _NOTE_MAX_SIZE:
                return i, j
            return None
    return None


def _body_lines(pages) -> List[tuple]:
    """Lignes (texte, mots avec police) de tout le document, page par page."""
    body_lines: List[tuple] = []
    for pi, p in enumerate(pages):
        for row in _lines(_sized_words(p)):
            for w in row["words"]:
                w["page"] = pi  # la géométrie des blocs compare des lignes de même page
            body_lines.append((row["text"], row["words"]))
        p.flush_cache()  # mémoire : les caches de pdfplumber pèsent lourd
    return body_lines


def _extract_paragraphs(body_lines: List[tuple]) -> Dict[int, "_ParaData"]:
    """Extrait, par numéro, les fragments stylés du paragraphe et ses sous-titres.

    Travail **ligne à ligne** sur les mots (avec police) pour conserver les
    italiques/gras. Découpe le corps en segments par marqueur « [N] » séquentiel
    (écarte les années « [2017] »). Le **bloc de sous-titres** d'un paragraphe =
    tout ce qui suit la dernière phrase du paragraphe précédent, jusqu'à son
    marqueur — voir `_block_split` / `_split_into_headings`."""
    baseline = _body_baseline(body_lines)

    # Segments : lignes de [N] (incluse) jusqu'avant [N+1]. `pre` = avant [1].
    pre: List[tuple] = []
    segments: List[dict] = []
    notes: List[dict] = []  # {"num", "lines", "seg"} — notes de bas de page
    expected = 1
    cur: Optional[dict] = None
    for text, words in body_lines:
        m = _LINE_MARKER.match(text)
        if m and int(m.group(1)) == expected:
            cur = {"n": expected, "lines": [(text, words)], "calls": set()}
            segments.append(cur)
            expected += 1
        elif cur is None:
            pre.append((text, words))
        elif _is_note_line(words):
            # Hors du flux : une note commence par son numéro en exposant ; sans
            # numéro, la ligne prolonge la note précédente (note sur 2 pages).
            first = words[0]
            if first["text"].isdigit() and first.get("size", 12.0) < _CALL_MAX_SIZE or not notes:
                notes.append({"num": first["text"], "lines": [], "seg": cur["n"],
                              "page": first.get("page", 0)})
            notes[-1]["lines"].append((text, words))
        else:
            cur["lines"].append((text, words))
            cur["calls"].update((w["text"], w.get("page", 0)) for w in words if _is_call(w))

    if not segments:
        return {}

    # Le bloc-titre en fin d'un segment appartient au paragraphe SUIVANT.
    _, pending = _block_split(pre, baseline)  # titres confirmés du 1er paragraphe
    pending_cand = _candidate_block(pre)  # titres candidats (réconciliation)
    result: Dict[int, "_ParaData"] = {}
    for i, seg in enumerate(segments):
        if i + 1 == len(segments):
            # Dernier paragraphe : aucun paragraphe ne suit, donc aucun bloc de
            # sous-titres à détacher (`_block_split` y enverrait des lignes vers
            # un paragraphe inexistant — perdues). On coupe seulement la queue
            # du document (dispositif + procureurs), repérée par structure.
            lines = seg["lines"]
            prose, tail = lines[: _tail_start(lines, baseline)], []
        else:
            prose, tail = _block_split(seg["lines"], baseline)
        blocks = _lines_to_blocks(prose, baseline)
        result[seg["n"]] = (
            blocks,
            _split_into_headings(pending),
            _split_into_headings(pending_cand, drop_fragments=True),
        )
        pending = tail
        pending_cand = _candidate_block(seg["lines"])

    # Chaque note va au paragraphe qui porte son appel **sur la même page** (une
    # note est imprimée au bas de la page de son appel ; un exposant « m² » ailleurs
    # n'est pas un appel, 21323) ; repli : le paragraphe où elle est imprimée.
    # Bloc distinct, après la prose du paragraphe.
    for note in notes:
        key = (note["num"], note["page"])
        hits = [s["n"] for s in segments if key in s["calls"] and s["n"] <= note["seg"]]
        target = hits[-1] if hits else note["seg"]
        runs = _normalize_runs(_join_lines([w for _t, w in note["lines"]]))
        if runs:
            result[target][0].append(TextBlock(runs=runs, indent=1, kind="footnote"))
    return result


def _body_baseline(body_lines: List[tuple]) -> float:
    """Marge de gauche du corps (x0 le plus fréquent) ; ~90 pour les PDF CSC.

    Sert d'origine au calcul du retrait. Le corps domine largement les lignes,
    donc le x0 modal est la marge de base même en présence de citations/listes."""
    counts = Counter(
        round(words[0]["x0"]) for _t, words in body_lines if words
    )
    return float(counts.most_common(1)[0][0]) if counts else 90.0


# Ligne d'attribution d'opinion (« THE COURT — », « LA JUGE MOREAU — »).
_AUTHOR_DASH = "—"
# Lignes max à remonter pour trouver la ligne d'auteur : une table des matières
# imprimée peut en compter plus de 80 (20554 : mention de la 1re opinion perdue).
_LEAD_IN_LOOKBACK = 400


def _extract_lead_ins(
    body_lines: List[tuple], opinions: List[_Opinion], baseline: float
) -> Dict[int, str]:
    """Mention d'attribution verbatim avant la 1re ¶ de chaque opinion.

    Ancrée sur la ligne d'auteur en fin de « — » (« THE COURT — ») ; le
    préambule = l'alinéa juste au-dessus (`_preamble_start`, repéré par son
    retrait de 1re ligne) ; à défaut, les lignes au-dessus jusqu'à la dernière
    finissant par « . ». Reproduite « préambule\nauteur ». Travaille sur les
    lignes déjà extraites pour les paragraphes (pas de 2e lecture du PDF)."""
    texts = [t for t, _w in body_lines]
    result: Dict[int, str] = {}
    for op in opinions:
        idx = next(
            (i for i, l in enumerate(texts) if re.match(rf"^\s*\[{op.start}\]\s", l)),
            None,
        )
        if idx is None:
            result[op.start] = ""
            continue
        # Borne haute : le marqueur du ¶ précédent (on ne remonte jamais dans une
        # autre opinion), et au plus `_LEAD_IN_LOOKBACK` lignes.
        floor = max(-1, idx - 1 - _LEAD_IN_LOOKBACK)
        for i in range(idx - 1, floor, -1):
            if re.match(rf"^\s*\[{op.start - 1}\]\s", texts[i]):
                floor = i
                break
        j = idx - 1
        # Vraie ligne d'auteur seulement (pas une ligne de mots-clés du sommaire
        # qui finit aussi par « — »).
        while j > floor and not _is_author_line(body_lines, j):
            j -= 1
        if j <= floor:
            # Jugement rendu oralement : le préambule (« The judgment of the Court
            # was delivered orally by ») précède [N] et l'auteur (« THE CHIEF
            # JUSTICE — ») ouvre le ¶ lui-même. La mention = ce préambule ; il ne
            # devient plus le sous-titre du ¶1 (17 jugements oraux).
            if idx > 0 and _BY_END.search(texts[idx - 1]):
                start = _preamble_start(body_lines, idx, baseline)
                start = idx - 1 if start is None else start
                result[op.start] = re.sub(r"\s+", " ", " ".join(texts[start:idx])).strip()
            else:
                result[op.start] = ""
            continue
        author_line = re.sub(r"\s+", " ", texts[j]).strip()
        start = _preamble_start(body_lines, j, baseline)
        if start is None:
            start = j
            while start - 1 >= 0 and texts[start - 1].strip() and not texts[
                start - 1
            ].rstrip().endswith("."):
                start -= 1
        pre = re.sub(r"\s+", " ", " ".join(texts[start:j])).strip()
        result[op.start] = f"{pre}\n{author_line}" if pre else author_line
    return result


def _make_paragraph(number: int, data: "_ParaData") -> Paragraph:
    blocks, headings, candidates = data
    runs = [r for b in blocks for r in b.runs]
    text = " ".join(_runs_text(b.runs) for b in blocks).strip()
    return Paragraph(
        number=number,
        text=text,
        contains_quote=any(q in text for q in _QUOTE_CHARS),
        contains_citation=bool(_CITATION_HINT.search(text)),
        headings=headings,
        heading_candidates=candidates,
        runs=runs,
        blocks=blocks,
    )


# --------------------------------------------------------------------------- #
# Assemblage
# --------------------------------------------------------------------------- #
def _build_sections(
    opinions: List[_Opinion],
    paras: Dict[int, "_ParaData"],
    lead_ins: Dict[int, str],
    problems: List[str],
) -> List[Section]:
    """Répartit les paragraphes dans les sections annoncées par la couverture.

    **Aucun paragraphe n'est jamais écarté** : un paragraphe hors de toute plage
    annoncée (liste des motifs mal lue, comme l'ancien bogue du 21150 où la
    dissidence ¶144–297 disparaissait) est placé dans une **section de repli**
    (`SectionType.OTHER`, sans auteur ni plage) — une par suite continue de
    numéros — et signalé dans `problems`. Les sections sont ordonnées par numéro."""
    if not opinions:
        # Repli : une seule section majoritaire regroupant tous les paragraphes.
        all_paras = [_make_paragraph(n, paras[n]) for n in sorted(paras)]
        return [Section(type=SectionType.MAJORITY, author="", paragraphs=all_paras)]

    sections: List[Section] = []
    placed: set = set()
    for op in opinions:
        nums = [n for n in range(op.start, op.end + 1) if n in paras and n not in placed]
        placed.update(nums)
        sections.append(
            Section(
                type=op.type,
                author=op.author,
                paragraphs=[_make_paragraph(n, paras[n]) for n in nums],
                lead_in=lead_ins.get(op.start, ""),
                start=op.start,
                end=op.end,
            )
        )

    orphans = [n for n in sorted(paras) if n not in placed]
    runs: List[List[int]] = []
    for n in orphans:
        if runs and n == runs[-1][-1] + 1:
            runs[-1].append(n)
        else:
            runs.append([n])
    for run in runs:
        problems.append(
            f"Paragraphs {run[0]}–{run[-1]} are outside every range in the list of "
            "reasons; kept in a section of their own."
        )
        sections.append(
            Section(
                type=SectionType.OTHER,
                author="",
                paragraphs=[_make_paragraph(n, paras[n]) for n in run],
            )
        )
    sections.sort(key=lambda s: s.paragraphs[0].number if s.paragraphs else (s.start or 0))
    return sections


def parse_pdf(pdf_bytes: bytes) -> Decision:
    """Extrait la structure d'une décision depuis un PDF.

    Args:
        pdf_bytes: contenu du PDF en mémoire.

    Returns:
        Decision avec ses sections et paragraphes numérotés.
    """
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        pages = pdf.pages
        title, citation = _parse_header(pages[0])
        right = _cover_right_text(pages[0])
        # « APPEAL HEARD AND JUDGMENT RENDERED: … » (jugement à l'audience, motifs
        # plus tard) : une seule date pour les deux ; « APPEAL REHEARD » (20302).
        both = _find_cover_date(
            right, r"(?:APPEALS?\s+HEARD\s+AND\s+JUDGMENT\s+RENDERED|APPELS?\s+ENTENDUS?\s+ET\s+JUGEMENT\s+RENDU)"
        )
        hearing_date = both or _find_cover_date(
            right, r"(?:APPEALS?\s+(?:RE)?HEARD|APPELS?\s+(?:RÉ)?ENTENDUS?)"
        )
        decision_date = both or _find_cover_date(right, r"(?:JUDGMENT\s+RENDERED|JUGEMENT\s+RENDU)")
        appeal_from, catchwords = _extract_appeal_and_catchwords(pages)
        held = _extract_held(pages)
        parties = _extract_parties(pages[0])
        docket = _extract_docket(right)
        opinions, coram = _parse_opinions(pages)
        body = _body_lines(pages)
        paras = _extract_paragraphs(body)
        lead_ins = _extract_lead_ins(body, opinions, _body_baseline(body))
        del body

    problems: List[str] = []
    sections = _build_sections(opinions, paras, lead_ins, problems)
    return Decision(
        title=title,
        neutral_citation=citation,
        sections=sections,
        hearing_date=hearing_date,
        decision_date=decision_date,
        appeal_from=appeal_from,
        catchwords=catchwords,
        held=held,
        parties=parties,
        coram=coram,
        docket=docket,
        problems=problems,
    )
