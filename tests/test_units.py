"""Tests unitaires rapides (données synthétiques) des règles « rien ne se perd »."""

from __future__ import annotations

import parser as P
from aligner import _reconcile_headings
from audit import _check_lead_in, _diff_segment, _Line, _lead_in_zone, _tail_zone, check_structure
from models import Decision, Paragraph, SectionType, TextBlock, TextRun


def line(text: str, x0: float = 90.0):
    """Ligne au format du Parser : (texte, mots)."""
    words, x = [], x0
    for t in text.split():
        words.append({"text": t, "x0": x, "x1": x + 6 * len(t), "top": 0, "bottom": 10, "fontname": "Times"})
        x += 6 * len(t) + 4
    return (text, words)


# --- Queue du document (dispositif + procureurs) --------------------------- #
def test_tail_cut_at_disposition_paragraph_only():
    lines = [
        line("[5] The trial judge erred, and the Court of"),
        line("Appeal dismissed the claim. Le Procureur général du Canada"),
        line("Counsel for the Crown agreed, as we do."),
        line("Appeal dismissed with costs.", 148),
        line("Solicitors for the appellant: Smith LLP, Toronto.", 148),
        line("Solicitors for the respondent: Jones, Ottawa.", 148),
    ]
    assert P._tail_start(lines, 90.0) == 3


def test_tail_not_cut_without_counsel_run():
    lines = [
        line("[5] I would answer as follows:"),
        line("Appeal of the first question: no.", 148),
        line("Counsel need not be appointed.", 148),
        line("That is the answer.", 148),
    ]
    # « Counsel » n'ouvre pas une suite finale d'alinéas de procureurs.
    assert P._tail_start(lines, 90.0) == len(lines)


def test_last_paragraph_keeps_heading_like_tail():
    """Le dernier ¶ n'a pas de suivant : ses lignes finales ne partent pas en sous-titres."""
    body = [
        line("[1] First paragraph text ends here."),
        line("[2] Last paragraph text ends here."),
        line("Conclusion of the Matter"),
        line("Appeal allowed.", 148),
        line("Solicitors for the appellant: X, Toronto.", 148),
    ]
    paras = P._extract_paragraphs(body)
    text = " ".join(r.text for b in paras[2][0] for r in b.runs)
    assert "Conclusion of the Matter" in text
    assert "Appeal allowed" not in text and "Solicitors" not in text


# --- Sections : aucun paragraphe hors plage ne disparaît -------------------- #
def test_orphan_paragraphs_get_their_own_section():
    paras = {n: ([TextBlock([TextRun(f"para {n}")])], [], []) for n in range(1, 7)}
    ops = [P._Opinion(SectionType.MAJORITY, "A J.", 1, 3)]
    problems = []
    sections = P._build_sections(ops, paras, {}, problems)
    nums = [p.number for s in sections for p in s.paragraphs]
    assert nums == [1, 2, 3, 4, 5, 6]
    assert sections[-1].type == SectionType.OTHER
    assert problems and "4–6" in problems[0]


def test_structure_check_flags_range_mismatch():
    paras = {n: ([TextBlock([TextRun(f"para {n}")])], [], []) for n in range(1, 7)}
    problems = []
    sections = P._build_sections([P._Opinion(SectionType.MAJORITY, "A J.", 1, 3)], paras, {}, problems)
    d = Decision(title="t", neutral_citation="2025 SCC 1", sections=sections, problems=problems)
    probs = check_structure(d, "en")
    assert any("outside every range" in p for p in probs)
    assert any("last opinion ends at ¶3" in p for p in probs)


# --- Sous-titres ----------------------------------------------------------- #
def test_heading_with_year_is_kept():
    block = [line("(1) A Review of This Court’s Jurisprudence", 119), line("(a) Dunmore (2001)", 119)]
    assert P._split_into_headings(block) == ["(1) A Review of This Court’s Jurisprudence", "(a) Dunmore (2001)"]


def test_citation_fragment_returns_to_prose():
    seg = [
        line("[79] Parliament said so (Debates, at p. 4103 (Hon."),
        line("G. Boniface))."),
    ]
    prose, tail = P._block_split(seg, 90.0)
    assert tail == [] and len(prose) == 2


def test_headings_after_printed_toc_are_kept():
    block = [
        line("ROWE J. —"),
        line("TABLE OF CONTENTS"),
        line("Paragraph"),
        line("I. Overview 1"),
        line("II. Analysis 6"),
        line("I. Overview"),
    ]
    assert P._split_into_headings(block) == ["I. Overview"]


def test_heading_ending_with_dash_is_not_a_lead_in():
    block = [
        line("(3) L’article 718.201 : mauvais traitements à l’égard d’un partenaire intime —", 117),
        line("vulnérabilité des partenaires intimes de sexe féminin", 149),
    ]
    assert P._strip_lead_in(block) == block


def test_lead_in_preamble_found_by_indent():
    seg = [
        line("[147] I would dismiss the appeal."),
        line("The reasons of Wagner C.J. and Karakatsanis, O’Bonsawin and Moreau JJ.", 147),
        line("were delivered by"),
        line("KARAKATSANIS J. —", 147),
        line("I. Overview"),
    ]
    prose, tail = P._block_split(seg, 90.0)
    assert len(prose) == 1


# --- Réconciliation -------------------------------------------------------- #
def _para(n, text, headings=(), cands=()):
    return Paragraph(number=n, text=text, headings=list(headings), heading_candidates=list(cands),
                     blocks=[TextBlock([TextRun(text)])], runs=[TextRun(text)])


def test_promoted_heading_is_removed_from_previous_paragraph():
    en = {1: _para(1, "Body ends here. Bad Faith Is Not the Test"),
          2: _para(2, "Next.", cands=["Bad Faith Is Not the Test"])}
    fr = {1: _para(1, "Fin du texte."), 2: _para(2, "Suite.", headings=["La mauvaise foi n’est pas le critère"])}
    _reconcile_headings(fr, en)
    assert en[2].headings == ["Bad Faith Is Not the Test"]
    assert en[1].text == "Body ends here."


def test_oversized_candidate_is_not_promoted():
    quote = " ".join(["word"] * 60)
    en = {1: _para(1, "x"), 2: _para(2, "y", cands=[quote + " (b) Livent (2017)"])}
    fr = {1: _para(1, "x"), 2: _para(2, "y", headings=["b) Livent (2017)"])}
    _reconcile_headings(fr, en)
    assert en[2].headings == []


# --- Vérificateur ---------------------------------------------------------- #
def test_diff_reports_a_dropped_word_and_tolerates_resplit():
    seg = [_Line(90, "[3] The overused rule was wrong.")]
    missing, extra = _diff_segment("en", 3, seg, [], ["3", "the", "over", "used", "rule", "was"])
    assert [m.excerpt for m in missing] == ["wrong"]
    assert extra == []


def test_checker_allowed_zones_are_structural():
    seg = [
        _Line(90, "[92] I would allow the appeal."),
        _Line(147, "The reasons of Côté and Martin JJ. were delivered by"),
        _Line(147, "Côté J. —"),
        _Line(259, "TABLE OF CONTENTS"),
        _Line(95, "I. Overview [93]"),
        _Line(90, "I. Overview"),
    ]
    assert _lead_in_zone(seg, 90.0) == (1, 3, 5)
    tail = [
        _Line(90, "[9] The Court of"),
        _Line(90, "Appeal dismissed it."),
        _Line(148, "Appeal dismissed."),
        _Line(148, "Solicitors for the appellant: X."),
    ]
    assert _tail_zone(tail, 90.0) == 2


def test_lead_in_may_go_only_if_kept_in_banner():
    lines = [_Line(147, "The reasons of Côté J. were delivered by"), _Line(147, "CÔTÉ J. —")]
    assert _check_lead_in("en", 64, lines, "The reasons of Côté J. were delivered by\nCÔTÉ J. —") == []
    lost = _check_lead_in("en", 64, lines, "")
    assert lost and lost[0].para == 64 and lost[0].words == 10


def test_cover_without_citation_label_has_no_citation():
    """PDF du Recueil (S.C.R.) : pas de « CITATION: » en page 1 → pas de référence lue."""

    class Page:
        def __init__(self, rows):
            self.rows = rows

        def extract_words(self):
            out = []
            for top, text in self.rows:
                x = 93
                for w in text.split():
                    out.append({"text": w, "x0": x, "x1": x + 5, "top": top, "bottom": top + 9})
                    x += 6 * len(w) + 4
            return out

    reports = Page([(50, "116 R. v. HILBACH [2023] 1 S.C.R. 2023 SCC 3"), (80, "BETWEEN:")])
    assert P._parse_header(reports)[1] == ""
    judgment = Page([(50, "CITATION: R. v. Hilbach, 2023 SCC 3"), (80, "BETWEEN:")])
    assert P._parse_header(judgment)[1] == "2023 SCC 3"
