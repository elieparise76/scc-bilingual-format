"""Phase 3 — Aligner.

Apparie les paragraphes des versions française et anglaise par numéro, en
regroupant le résultat par section (avec l'auteur dans les deux langues).
"""

from __future__ import annotations

from typing import Dict, List, Optional

from models import AlignedSection, Decision, Paragraph, ParagraphPair, Section


def _para_index(decision: Decision) -> Dict[int, Paragraph]:
    return {p.number: p for s in decision.sections for p in s.paragraphs}


def _section_index(decision: Decision) -> Dict[int, Section]:
    return {p.number: s for s in decision.sections for p in s.paragraphs}


def _reconcile_headings(
    fr_paras: Dict[int, Paragraph], en_paras: Dict[int, Paragraph]
) -> None:
    """Réconciliation bilingue des sous-titres (par numéro de paragraphe).

    Les décisions CSC sont structurellement parallèles : un sous-titre à ¶N
    existe dans les deux langues. La détection mono-langue est fragile (titres
    non numérotés en anglais, débordements de citation finissant par « ). » ou
    « .) » selon la langue) → chaque langue en manque quelques-uns *différents*.

    Là où **une langue a un sous-titre confirmé** à ¶N et **l'autre aucun**, on
    **promeut le candidat** de l'autre langue (extraction permissive, l'autre
    langue servant de vérité terrain). On ne touche pas aux ¶ où les deux ont
    déjà détecté un sous-titre."""
    for n in sorted(set(fr_paras) & set(en_paras)):
        fr, en = fr_paras[n], en_paras[n]
        if fr.headings and not en.headings and _comparable(en.heading_candidates, fr.headings):
            en.headings = en.heading_candidates
            _drop_duplicate_tail(en_paras.get(n - 1), en.headings)
        elif en.headings and not fr.headings and _comparable(fr.heading_candidates, en.headings):
            fr.headings = fr.heading_candidates
            _drop_duplicate_tail(fr_paras.get(n - 1), fr.headings)


def _comparable(candidates: List[str], confirmed: List[str]) -> bool:
    """Le candidat a-t-il la **taille d'un titre** comparable au titre confirmé ?

    L'extraction permissive remonte tant que les lignes ne finissent pas une
    phrase : derrière une citation en bloc mal close, elle peut avaler toute la
    citation (20694 ¶68 : 130 mots de citation + « (b) Livent (2017) »).
    Promouvoir cela déplacerait de la prose dans un titre. Les décisions étant
    parallèles, un vrai titre a à peu près la même longueur dans les deux
    langues : on refuse un candidat de plus de 2× (+ 8 mots) le titre confirmé."""
    if not candidates:
        return False
    nc = len(" ".join(candidates).split())
    nf = len(" ".join(confirmed).split())
    return nc <= 2 * nf + 8


def _drop_duplicate_tail(prev: Optional[Paragraph], headings: List[str]) -> None:
    """Retire du ¶ précédent la copie exacte d'un sous-titre promu.

    Un sous-titre que le Parser n'a pas reconnu dans une langue (ex. « “Bad
    Faith” and “Abuse of Power” Are… », écarté car il commence par un guillemet)
    est resté **à la fin du paragraphe précédent** ; le promouvoir depuis les
    candidats le dupliquerait (prose de ¶N-1 *et* titre de ¶N). On ne retire que
    si la fin du ¶ précédent est **exactement** ce titre, mot pour mot (jetons
    séparés par des espaces) — sinon on ne touche à rien : rien ne se perd."""
    if prev is None or not prev.blocks:
        return
    target = " ".join(headings).split()
    if not target:
        return
    tokens = " ".join("".join(r.text for r in b.runs) for b in prev.blocks).split()
    if len(tokens) <= len(target) or tokens[-len(target):] != target:
        return
    remaining = len(target)
    while remaining and prev.blocks:
        block = prev.blocks[-1]
        while remaining and block.runs:
            run = block.runs[-1]
            toks = run.text.rstrip().split(" ")
            # Jetons du run (le run peut finir/commencer au milieu d'espaces).
            words = [t for t in toks if t]
            take = min(remaining, len(words))
            keep = words[: len(words) - take]
            remaining -= take
            if keep:
                lead = " " if run.text[:1] == " " else ""
                run.text = lead + " ".join(keep)
                break
            block.runs.pop()
        if not block.runs:
            prev.blocks.pop()
        elif remaining == 0:
            block.runs[-1].text = block.runs[-1].text.rstrip()
    prev.runs = [r for b in prev.blocks for r in b.runs]
    prev.text = " ".join("".join(r.text for r in b.runs) for b in prev.blocks).strip()


def align(decision_fr: Decision, decision_en: Decision) -> List[AlignedSection]:
    """Apparie ¶N_FR ↔ ¶N_EN, regroupé par section.

    Un paragraphe présent dans une seule version donne une paire dont l'autre
    côté est None. Le type de section et les auteurs proviennent de la version
    française en priorité (repli sur l'anglaise).

    Args:
        decision_fr: version française parsée.
        decision_en: version anglaise parsée.

    Returns:
        Liste d'AlignedSection, dans l'ordre des numéros de paragraphe.
    """
    fr_paras = _para_index(decision_fr)
    en_paras = _para_index(decision_en)
    _reconcile_headings(fr_paras, en_paras)
    fr_sec = _section_index(decision_fr)
    en_sec = _section_index(decision_en)

    all_numbers = sorted(set(fr_paras) | set(en_paras))

    sections: List[AlignedSection] = []
    current_key = None
    for n in all_numbers:
        fs = fr_sec.get(n)
        es = en_sec.get(n)
        ref = fs or es  # au moins un des deux existe
        section_type = ref.type
        author_fr = fs.author if fs else ""
        author_en = es.author if es else ""

        key = (section_type, author_fr, author_en)
        if key != current_key:
            sections.append(
                AlignedSection(
                    type=section_type,
                    author_fr=author_fr,
                    author_en=author_en,
                    lead_in_fr=fs.lead_in if fs else "",
                    lead_in_en=es.lead_in if es else "",
                    pairs=[],
                )
            )
            current_key = key

        sections[-1].pairs.append(
            ParagraphPair(
                number=n,
                section_type=section_type,
                fr=fr_paras.get(n),
                en=en_paras.get(n),
            )
        )
    return sections
