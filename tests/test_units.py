"""Tests unitaires rapides (données synthétiques) des règles « rien ne se perd »."""

from __future__ import annotations

import parser as P
from aligner import _reconcile_headings
from audit import _check_lead_in, _diff_segment, _Line, _lead_in_zone, _tail_zone, check_structure
from models import Decision, Paragraph, SectionType, TextBlock, TextRun


def line(text: str, x0: float = 90.0, top: float = 0.0, page: int = 0):
    """Ligne au format du Parser : (texte, mots)."""
    words, x = [], x0
    for t in text.split():
        words.append({"text": t, "x0": x, "x1": x + 6 * len(t), "top": top, "bottom": top + 10,
                      "fontname": "Times", "page": page})
        x += 6 * len(t) + 4
    return (text, words)


def stack(*specs):
    """Lignes empilées : (texte, x0, écart au-dessus en pt[, page]) — corps 28,
    interligne simple 14, blanc de titre 50 ; changement de page = top remis à 100."""
    out, top, page = [], 100.0, 0
    for spec in specs:
        text, x0, gap = spec[:3]
        if len(spec) > 3 and spec[3] != page:
            page, top = spec[3], 100.0
        else:
            top += gap
        out.append(line(text, x0, top, page))
    return out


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
    body = stack(
        ("[1] First paragraph text ends here.", 90, 0),
        ("[2] Last paragraph text ends here.", 90, 50),
        ("Conclusion of the Matter", 90, 52),
        ("Appeal allowed.", 148, 52),
        ("Solicitors for the appellant: X, Toronto.", 148, 52),
    )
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
    block = stack(("(1) A Review of This Court’s Jurisprudence", 119, 0), ("(a) Dunmore (2001)", 119, 49))
    assert P._split_into_headings(block) == ["(1) A Review of This Court’s Jurisprudence", "(a) Dunmore (2001)"]


def test_citation_fragment_returns_to_prose():
    seg = stack(
        ("[79] Parliament said so (Debates, at p. 4103 (Hon.", 90, 0),
        ("G. Boniface)).", 90, 28),
    )
    prose, tail = P._block_split(seg, 90.0)
    assert tail == [] and len(prose) == 2


# --- Sous-titres par la géométrie (blancs et interlignes) ------------------- #
def test_prose_line_like_outline_prefix_stays_in_paragraph():
    """21317 ¶121 : la dernière ligne « (1970) (now s. 495(3) Cr. C.) … » suit la
    précédente à l'interligne du corps : c'est de la prose, pas un titre."""
    seg = stack(
        ("[121] The wording of the former s. 450(3) Cr. C.", 90, 0),
        ("(1970) (now s. 495(3) Cr. C.) must be interpreted in light of this reality.", 90, 28),
    )
    assert P._block_split(seg, 90.0)[1] == []


def test_heading_set_off_by_blank_is_a_heading_whatever_its_punctuation():
    """20276 FR ¶14 : un titre qui déborde sur une ligne finissant par « k) »."""
    seg = stack(
        ("[13] … non coupable d’homicide involontaire coupable.", 90, 0),
        ("B. Cour d’appel du Nunavut, 2022 NUCA 9 (les juges Schutz, Campbell et", 90, 51),
        ("Pentelechuk)", 119, 14),
    )
    prose, tail = P._block_split(seg, 90.0)
    assert len(prose) == 1
    assert P._split_into_headings(tail) == [
        "B. Cour d’appel du Nunavut, 2022 NUCA 9 (les juges Schutz, Campbell et Pentelechuk)"
    ]


def test_quoted_list_item_is_not_a_heading():
    """20408 ¶55 / 21126 ¶28 : item d'une liste citée au retrait d'une citation."""
    seg = stack(
        ("[28] The issues are:", 90, 0),
        ("1. Did the Court of Appeal have jurisdiction?", 148, 52),
        ("2. Should this Court stay further proceedings?", 148, 40),
    )
    assert P._block_split(seg, 90.0)[1] == []
    seg = stack(
        ("[27] Mr. Winsor died. The issues follow.", 90, 0),
        ("3. Should this Court stay further proceedings?", 148, 52),
    )
    assert P._block_split(seg, 90.0)[1] == []


def test_headings_split_across_page_break():
    seg = stack(
        ("[9] Mr. Burke performed CPR on Mr. Winsor, but he died.", 90, 0),
        ("III. Judgments Below", 90, 52),
        ("A. Nunavut Court of Justice (Charlesworth J.)", 90, 0, 1),
    )
    prose, tail = P._block_split(seg, 90.0)
    assert P._split_into_headings(tail) == ["III. Judgments Below", "A. Nunavut Court of Justice (Charlesworth J.)"]


def test_unnumbered_heading_ending_with_abbreviation():
    seg = stack(
        ("[23] … in the accused’s trial.", 90, 0),
        ("IV. Analysis", 90, 52),
        ("Powers of Arrest Provided for in Section 495 Cr. C.", 119, 49),
    )
    prose, tail = P._block_split(seg, 90.0)
    assert P._split_into_headings(tail) == ["IV. Analysis", "Powers of Arrest Provided for in Section 495 Cr. C."]


def test_prose_resuming_after_quote_is_not_a_heading():
    seg = stack(
        ("[40] The section reads:", 90, 0),
        ("No person shall be deprived thereof.", 148, 52),
        ("That is the rule.", 90, 50),
    )
    assert P._block_split(seg, 90.0)[1] == []


def test_headings_after_printed_toc_are_kept():
    block = stack(
        ("ROWE J. —", 147, 0),
        ("TABLE OF CONTENTS", 259, 50),
        ("Paragraph", 504, 21),
        ("I. Overview 1", 95, 22),
        ("II. Analysis 6", 95, 25),
        ("I. Overview", 90, 50),
    )
    assert P._split_into_headings(block) == ["I. Overview"]


def test_heading_ending_with_dash_is_not_a_lead_in():
    block = stack(
        ("(3) L’article 718.201 : mauvais traitements à l’égard d’un partenaire intime —", 117, 0),
        ("vulnérabilité des partenaires intimes de sexe féminin", 149, 14),
    )
    assert P._strip_lead_in(block) == block


def test_lead_in_preamble_found_by_indent():
    seg = stack(
        ("[147] I would dismiss the appeal.", 90, 0),
        ("The reasons of Wagner C.J. and Karakatsanis, O’Bonsawin and Moreau JJ.", 147, 52),
        ("were delivered by", 90, 27),
        ("KARAKATSANIS J. —", 147, 52),
        ("I. Overview", 90, 52),
    )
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


# --- Notes de bas de page --------------------------------------------------- #
def _sized(lines, size):
    for _t, ws in lines:
        for w in ws:
            w["size"] = size
    return lines


def test_footnote_leaves_running_text_and_follows_its_call():
    """20480 : la note 2 (10 pt, bas de page) s'insérait au milieu d'une phrase."""
    p1 = _sized(stack(("[1] First paragraph ends here.", 90, 0)), 12.0)
    p2 = _sized(stack(("[2] Rules were set in the 19th century.", 90, 50), ("These Acts contain a", 90, 28)), 12.0)
    call = line("2", 330, p2[0][1][0]["top"] - 1)
    call[1][0]["size"] = 8.0
    p2[0][1].append(call[1][0])
    note = _sized(stack(("2 For Alberta, see the Sale of Goods Act.", 90, 300)), 10.0)
    note[0][1][0]["size"] = 6.5
    rest = _sized([line("variety of rules.", 90, 100, page=1)], 12.0)
    paras = P._extract_paragraphs(p1 + p2 + note + rest)
    blocks2 = paras[2][0]
    body = " ".join(r.text for b in blocks2 if b.kind == "text" for r in b.runs)
    assert "Alberta" not in body and body.endswith("contain a variety of rules.")
    notes = [b for b in blocks2 if b.kind == "footnote"]
    assert len(notes) == 1 and "".join(r.text for r in notes[0].runs).startswith("2 For Alberta")
    assert any(r.superscript and r.text.strip() == "2" for r in blocks2[0].runs)
    assert not any(b.kind == "footnote" for b in paras[1][0])


def test_hyphen_at_line_end_is_rejoined_without_space():
    lines = stack(("[1] The decision-", 90, 0), ("maker relied on R.S.C. 1985, c. C-", 90, 28), ("47 as amended — and", 90, 28), ("so on.", 90, 28))
    text = " ".join(r.text for b in P._lines_to_blocks(lines, 90.0) for r in b.runs)
    assert "decision-maker relied" in text and "c. C-47 as" in text and "— and so on." in text


# --- Page de garde et jugements oraux -------------------------------------- #
def test_cover_docket_plural_and_roles():
    assert P._extract_docket("DOCKETS: 40095, 40447\nKing") == "40095, 40447"
    assert P._extract_docket("DOSSIER : 40498") == "40498"
    assert P._ROLE_WORDS.match("Appelante") and P._ROLE_WORDS.match("Intimées")


def test_oral_judgment_preamble_is_the_lead_in_not_a_heading():
    body = stack(
        ("Francesca Ferguson and Nooral Ahmed, for the respondent.", 130, 0),
        ("The judgment of the Court was delivered orally by", 130, 52),
        ("[1] THE CHIEF JUSTICE — The respondent was acquitted.", 72, 52),
        ("[2] The appeal is dismissed.", 72, 52),
    )
    ops = [P._Opinion(SectionType.MAJORITY, "The Chief Justice", 1, 2)]
    paras = P._extract_paragraphs(body)
    assert paras[1][1] == []  # pas de sous-titre
    assert P._extract_lead_ins(body, ops, 72.0)[1] == "The judgment of the Court was delivered orally by"


# --- Glyphes accolés au changement de police -------------------------------- #
def _w(text, x0, x1, italic=False, top=100.0):
    font = "TimesNewRomanPS-ItalicMT" if italic else "TimesNewRomanPSMT"
    return {"text": text, "x0": x0, "x1": x1, "top": top, "size": 12.0, "fontname": font}


def test_font_change_without_gap_adds_no_space():
    # pdfplumber coupe « Charter. » en « Charter » (italique) + « . » (romain) : écart
    # 0,1 pt dans le PDF, donc pas d'espace (21777 : « of the Charter . As »).
    words = [_w("of", 50, 60), _w("the", 62.4, 78), _w("Charter", 80.4, 120, italic=True),
             _w(".", 120.1, 123), _w("As", 125.5, 138), _w("(", 140.9, 144),
             _w("Ford", 144.3, 165, italic=True), _w(",", 165.0, 168), _w("para.", 170.4, 190)]
    runs = P._normalize_runs(P._line_runs(words))
    assert "".join(r.text for r in runs) == "of the Charter. As (Ford, para."
    assert [r.text for r in runs if r.italic] == ["Charter", "Ford"]
    assert P._join_words(words) == "of the Charter. As (Ford, para."


def test_real_space_at_font_change_is_kept():
    # Vraie espace (≈ 2,4 pt) entre un mot romain et un mot italique : conservée.
    words = [_w("the", 50, 66), _w("Charter", 68.4, 108, italic=True), _w("is", 110.4, 118)]
    assert "".join(r.text for r in P._normalize_runs(P._line_runs(words))) == "the Charter is"


def test_parsed_samples_have_no_space_before_period_or_comma():
    # Sur les PDF réels : aucune espace avant « . » ou « , » qui suit un mot
    # (le français met une espace avant « : ; ! ? » et dans « », jamais avant . ,).
    import re
    from pathlib import Path
    for name in ("20264_en", "20264_fr"):
        d = P.parse_pdf((Path(__file__).parent.parent / "samples" / f"{name}.pdf").read_bytes())
        bad = [m.group(0) for s in d.sections for p in s.paragraphs
               for b in p.blocks for m in re.finditer(r"\w{2,} [.,](?! ?\.)(?!\d)", "".join(r.text for r in b.runs))]
        assert bad == [], (name, bad[:5])
