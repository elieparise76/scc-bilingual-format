"""Structures de données partagées par tout le pipeline.

Le Parser produit des `Decision`, l'Aligner produit des `ParagraphPair`,
le Renderer consomme les deux.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from typing import List, Optional, Tuple


class SectionType(str, Enum):
    MAJORITY = "majority"
    CONCURRING = "concurring"
    DISSENT = "dissent"
    HEADNOTES = "headnotes"
    OTHER = "other"


@dataclass
class TextRun:
    """Un fragment de texte avec sa mise en forme inline (italique/gras).

    Permet de reproduire dans le `.docx` les italiques (noms d'arrêts, termes
    latins, emphase…) et le gras présents dans le PDF source. Le soulignement
    et le surlignage ne sont pas exposés par pdfplumber (et n'apparaissent pas
    dans les PDF officiels de la CSC).
    """

    text: str
    italic: bool = False
    bold: bool = False
    # Appel de note de bas de page (chiffre en exposant dans le PDF, ex. « century.² »).
    superscript: bool = False


@dataclass
class TextBlock:
    """Un bloc de texte d'un paragraphe, avec son niveau de retrait.

    `indent` = 0 pour la prose courante (corps), >= 1 pour le texte « en
    retrait » dans le PDF (citation en bloc, extrait législatif, liste
    énumérée). Le Renderer rend chaque bloc indent>=1 indenté et en corps plus
    petit, comme un paragraphe distinct. Un paragraphe « normal » a un seul bloc
    à `indent=0` ; un paragraphe qui introduit une citation/liste en a plusieurs
    (prose, puis bloc(s) en retrait, puis éventuellement la prose qui reprend).
    """

    runs: List[TextRun] = field(default_factory=list)
    indent: int = 0
    # "text" (corps, citation, liste) ou "footnote" : note de bas de page rattachée
    # au paragraphe qui porte son appel, placée après sa prose (le PDF l'imprime
    # au bas de la page ; la lire dans le flux l'insérait au milieu d'une phrase).
    kind: str = "text"


@dataclass
class Paragraph:
    number: int
    text: str  # texte brut (heuristiques, nettoyage de queue)
    contains_quote: bool = False
    contains_citation: bool = False
    # Sous-titres du plan (ex. « II. Contexte », « A. … », « (1) … ») qui
    # précèdent ce paragraphe dans le corps. Plusieurs niveaux peuvent
    # s'empiler avant un même paragraphe.
    headings: List[str] = field(default_factory=list)
    # Sous-titres « candidats » : extraction permissive du bloc avant ce
    # paragraphe, utilisée seulement en réconciliation bilingue (l'Aligner les
    # promeut si l'autre langue confirme un sous-titre à ce numéro). Voir
    # parser._candidate_block et aligner._reconcile_headings.
    heading_candidates: List[str] = field(default_factory=list)
    # Texte découpé en fragments stylés (italique/gras) pour le rendu fidèle.
    # Concaténation à plat de tous les `blocks` (heuristiques, nettoyage de queue).
    runs: List[TextRun] = field(default_factory=list)
    # Texte découpé en blocs selon le retrait (corps vs citation/liste indentée).
    blocks: List["TextBlock"] = field(default_factory=list)


@dataclass
class Section:
    type: SectionType
    author: str  # ex. "Le juge Wagner" (depuis le bloc d'opinions de la couverture)
    paragraphs: List[Paragraph] = field(default_factory=list)
    # Mention d'attribution verbatim du corps, ex. « English version of the
    # judgment delivered by\nTHE COURT — » ou « Le jugement suivant a été rendu
    # par\nLA COUR — ». Reproduite telle quelle dans le bandeau d'opinion.
    lead_in: str = ""
    # Plage de paragraphes annoncée par la liste des motifs de la couverture
    # (« paras. 1 to 92 »). None pour une section de repli (paragraphes hors de
    # toute plage annoncée — voir parser._build_sections).
    start: Optional[int] = None
    end: Optional[int] = None


@dataclass
class Decision:
    title: str
    neutral_citation: str  # ex. "2024 CSC 5"
    sections: List[Section] = field(default_factory=list)
    hearing_date: str = ""   # date d'audition, ex. "March 26, 2024"
    decision_date: str = ""  # date du jugement, ex. "February 9, 2024"
    appeal_from: str = ""    # ex. "ON APPEAL FROM THE COURT OF APPEAL FOR QUEBEC"
    catchwords: str = ""     # mots-clés/tags du sommaire (bloc en italique)
    held: str = ""           # mention « Held (…): … » / « Arrêt (…) : … »
    parties: List[Tuple[str, str]] = field(default_factory=list)  # (nom, rôle)
    coram: List[str] = field(default_factory=list)   # texte brut du CORAM
    docket: str = ""         # numéro de dossier, ex. « 40137 »
    # Anomalies de structure relevées par le Parser (phrases en clair), ex. des
    # paragraphes hors de toute plage annoncée. Reprises dans le rapport d'audit.
    problems: List[str] = field(default_factory=list)

    @property
    def paragraphs(self) -> List[Paragraph]:
        """Tous les paragraphes, toutes sections confondues."""
        return [p for s in self.sections for p in s.paragraphs]


@dataclass
class ParagraphPair:
    """Une paire FR/EN alignée par numéro de paragraphe.

    L'un des deux côtés peut être None si le paragraphe n'existe que dans
    une seule version.
    """

    number: int
    section_type: SectionType
    fr: Optional[Paragraph] = None
    en: Optional[Paragraph] = None


@dataclass
class AlignedSection:
    """Une section dont les paragraphes FR/EN sont appariés.

    Porte l'auteur dans les deux langues (« La juge Martin » / « Martin J. »)
    pour permettre au Renderer d'écrire des bandeaux bilingues.
    """

    type: SectionType
    author_fr: str
    author_en: str
    pairs: List[ParagraphPair] = field(default_factory=list)
    # Mentions d'attribution verbatim (par. ci-dessus), une par langue.
    lead_in_fr: str = ""
    lead_in_en: str = ""
