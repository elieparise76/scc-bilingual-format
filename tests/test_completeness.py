"""Intégralité sur données réelles : `samples/` (toujours) et `.corpus/` (si présent).

Les décisions entières du corpus se vérifient avec la CLI (un processus par
décision) : `python audit.py <dossier .corpus>`. Ici : les échantillons, le cas
du 21150, et un test « tout le corpus » activé par SCC_CORPUS_ALL=1.
"""

from __future__ import annotations

import json
import os
import subprocess
import sys

import pytest

from audit import audit, check_docx, format_result
from conftest import CORPUS, ROOT, parsed


@pytest.mark.parametrize("item", ["20264", "20701", "20546"])
def test_samples_complete(item):
    en, fr, dec_en, dec_fr, _sections = parsed(item)
    r = audit(en, fr, dec_en, dec_fr)
    assert r.missing == []
    assert r.complete, r.problems


def test_samples_opinion_ranges():
    expected = {
        "20264": [(1, 137)],
        "20701": [(1, 92), (93, 144)],
        "20546": [(1, 119), (120, 253), (254, 383)],
    }
    for item, ranges in expected.items():
        _en, _fr, dec_en, dec_fr, _s = parsed(item)
        for d in (dec_en, dec_fr):
            assert [(s.start, s.end) for s in d.sections] == ranges
            assert [p.number for p in d.paragraphs] == list(range(1, ranges[-1][1] + 1))


def test_last_paragraph_ends_before_disposition():
    _en, _fr, dec_en, dec_fr, _s = parsed("20546")
    last_en = dec_en.paragraphs[-1]
    assert last_en.number == 383
    assert last_en.text.endswith("Question 2: No.")
    assert "Solicitors" not in last_en.text and "Appeal dismissed" not in last_en.text


def test_docx_readback(tmp_path):
    import main as M

    en, fr, dec_en, dec_fr, sections = parsed("20264")
    path = M.write_docx(sections, dec_en, dec_fr, str(tmp_path / "out.docx"))
    missing, problems = check_docx(path, {"en": dec_en, "fr": dec_fr})
    assert missing == [] and problems == []

    # Un paragraphe tronqué dans le .docx doit être détecté.
    p = dec_en.paragraphs[10]
    saved = [list(b.runs) for b in p.blocks]
    p.blocks[-1].runs = p.blocks[-1].runs[:-1] or [p.blocks[-1].runs[0]]
    p.blocks[-1].runs[-1] = type(p.blocks[-1].runs[-1])(p.blocks[-1].runs[-1].text[:20])
    path2 = M.write_docx(sections, dec_en, dec_fr, str(tmp_path / "cut.docx"))
    for b, runs in zip(p.blocks, saved):
        b.runs = runs
    missing, _ = check_docx(path2, {"en": dec_en, "fr": dec_fr})
    assert any(m.lang == "en" and m.para == p.number for m in missing)


# --- Corpus ---------------------------------------------------------------- #
def test_21150_dissent_is_kept():
    """2025 SCC 27 : la dissidence (¶144–297) est listée en haut de la page 2."""
    en, fr, dec_en, dec_fr, _s = parsed("21150")
    for d in (dec_en, dec_fr):
        assert [(s.type.value, s.start, s.end) for s in d.sections] == [
            ("majority", 1, 143),
            ("dissent", 144, 297),
        ]
        assert [p.number for p in d.paragraphs] == list(range(1, 298))
    r = audit(en, fr, dec_en, dec_fr)
    assert r.complete, r.problems[:5]


def test_old_format_is_refused():
    from parser import parse_pdf

    from conftest import pdf_pair

    en, fr = pdf_pair("18160")
    r = format_result(parse_pdf(en), parse_pdf(fr))
    assert not r.format_ok


@pytest.mark.skipif(not os.environ.get("SCC_CORPUS_ALL"), reason="long : SCC_CORPUS_ALL=1")
def test_whole_corpus(tmp_path):
    """Chaque décision du corpus : format refusé, ou complète. Un processus par décision."""
    if CORPUS is None:
        pytest.skip("corpus absent")
    out = tmp_path / "corpus.json"
    subprocess.run(
        [sys.executable, str(ROOT / "audit.py"), str(CORPUS), "--json", str(out)],
        capture_output=True, text=True,
    )
    results = json.loads(out.read_text())
    lost = [r["item"] for r in results if r.get("format_ok") and not r.get("complete")]
    assert lost == []


# Décisions du corpus où l'audit de novembre 2026 a trouvé une perte (ou un
# défaut de structure) : chacune doit désormais être complète. Une par test.
REGRESSIONS = [
    "20302",  # liste des motifs sur 2 pages (constat 1)
    "20504",  # aucune plage sur la page du CORAM + titre « (2018) » (constats 2, 6)
    "20554",  # mention de la 1re opinion au-delà de 80 lignes (table imprimée)
    "20723",  # « J. Wilson-Raybould)). » + préambule finissant par « JJ. »
    "20977",  # auteur en casse mixte, table numérotée « [88] »
    "21317",  # dernière ligne « (1970) (now s. 495(3) Cr. C.) … » (constat 5)
    "21532",  # annexe « Timeline » contenant « Counsel indicates… » (constat 8)
    "21699",  # sous-titre finissant par « — »
]


@pytest.mark.parametrize("item", REGRESSIONS)
def test_corpus_regressions_complete(item):
    en, fr, dec_en, dec_fr, _s = parsed(item)
    r = audit(en, fr, dec_en, dec_fr)
    assert r.complete, r.problems[:5]


@pytest.mark.parametrize("item", ["20736", "20755", "21746", "21506", "19389", "19639"])
def test_unsupported_pdfs_refused(item):
    """Numéros-images (20736 EN, 20755), audience non numérotée (21746), motifs à
    suivre (21506), PDF du Recueil (19639 ; 19389 : anglais Recueil, français jugement)."""
    from parser import parse_pdf

    from conftest import pdf_pair

    en, fr = pdf_pair(item)
    assert not format_result(parse_pdf(en), parse_pdf(fr)).format_ok
