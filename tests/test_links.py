"""Option `--links {all,statutes,none}` : familles de citations transformées en
hyperliens. Le texte et son découpage en runs sont identiques dans les trois
modes ; seuls l'habillage `w:hyperlink`, sa couleur et son soulignement changent."""

from __future__ import annotations

import json
import sys
from pathlib import Path

import pytest
from docx import Document

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import citation_link as CL  # noqa: E402
import main as M  # noqa: E402
from conftest import SAMPLES  # noqa: E402
from models import TextRun  # noqa: E402

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

TEXTS = {
    "en": ("See R. v. Smith, 2024 SCC 5, the Criminal Code, R.S.C. 1985, c. C-46, "
           "and the Act, S.C. 2010, c. 5, at para. 3."),
    "fr": ("Voir R. c. Smith, 2024 CSC 5, le Code criminel, L.R.C. 1985, c. C-46, "
           "et la Loi, L.C. 2010, c. 5, par. 3."),
}
CITES = {
    "en": ("2024 SCC 5", "R.S.C. 1985, c. C-46", "S.C. 2010, c. 5"),
    "fr": ("2024 CSC 5", "L.R.C. 1985, c. C-46", "L.C. 2010, c. 5"),
}
URLS = {
    "en": ("https://www.canlii.org/en/ca/scc/doc/2024/2024scc5/2024scc5.html",
           "https://laws-lois.justice.gc.ca/eng/acts/C-46/",
           "https://laws-lois.justice.gc.ca/eng/AnnualStatutes/2010_5/page-1.html"),
    "fr": ("https://www.canlii.org/fr/ca/csc/doc/2024/2024csc5/2024csc5.html",
           "https://laws-lois.justice.gc.ca/fra/lois/C-46/",
           "https://laws-lois.justice.gc.ca/fra/LoisAnnuelles/2010_5/page-1.html"),
}


def _emit(lang, mode, italic=False):
    doc = Document()
    para = doc.add_paragraph()
    CL.emit_runs(para, [TextRun(TEXTS[lang], italic=italic)], links=mode)
    return para


def _runs(para):
    """[(texte, couleur, souligné, italique, url ou None)] dans l'ordre du document."""
    out = []
    for r in para._p.iter(f"{W}r"):
        parent = r.getparent()
        url = None
        if parent.tag == f"{W}hyperlink":
            url = para.part.rels[parent.get(f"{R}id")].target_ref
        rpr = r.find(f"{W}rPr")
        color = rpr.find(f"{W}color") if rpr is not None else None
        und = rpr.find(f"{W}u") if rpr is not None else None
        ital = rpr is not None and rpr.find(f"{W}i") is not None
        out.append(("".join(t.text for t in r.iter(f"{W}t")),
                    color.get(f"{W}val") if color is not None else None,
                    und is not None, ital, url))
    return out


EXPECTED_LINKED = {"all": (0, 1, 2), "statutes": (1, 2), "none": ()}


@pytest.mark.parametrize("lang", ["en", "fr"])
@pytest.mark.parametrize("mode", CL.LINK_MODES)
def test_mode_links_and_style(lang, mode):
    para = _emit(lang, mode)
    runs = _runs(para)
    # Texte identique, découpé aux mêmes endroits dans tous les modes.
    assert "".join(r[0] for r in runs) == TEXTS[lang]
    assert [r[0] for r in runs] == [r[0] for r in _runs(_emit(lang, "all"))]
    for i, cite in enumerate(CITES[lang]):
        (run,) = [r for r in runs if r[0] == cite]
        if i in EXPECTED_LINKED[mode]:
            assert run[4] == URLS[lang][i]
            assert run[1] == CL._LINK_COLOR and run[2] is True
        else:
            assert run[4] is None and run[1] is None and run[2] is False
    # Aucun autre lien, aucune relation externe superflue.
    linked = [r[4] for r in runs if r[4]]
    assert linked == [URLS[lang][i] for i in EXPECTED_LINKED[mode]]
    hyper = [rel for rel in para.part.rels.values() if rel.reltype.endswith("/hyperlink")]
    assert sorted(rel.target_ref for rel in hyper) == sorted(linked)
    # Texte hors citation : jamais coloré ni souligné.
    for text, color, und, _, url in runs:
        if url is None:
            assert color is None and und is False


@pytest.mark.parametrize("mode", CL.LINK_MODES)
def test_plain_citation_keeps_surrounding_style(mode):
    runs = _runs(_emit("en", mode, italic=True))
    assert all(r[3] for r in runs)  # italique conservé, lien ou non


@pytest.mark.parametrize("lang", ["en", "fr"])
def test_unlinked_citation_carries_empty_style(lang):
    # Le style vide garde la citation en portion distincte pour LibreOffice
    # (pas de crénage à ses bords → même mise en page qu'un lien).
    para = _emit(lang, "none")
    styled = [
        "".join(t.text for t in r.iter(f"{W}t"))
        for r in para._p.iter(f"{W}r")
        if r.find(f"{W}rPr/{W}rStyle") is not None
        and r.find(f"{W}rPr/{W}rStyle").get(f"{W}val") == CL.PLAIN_CITATION_STYLE
    ]
    assert styled == list(CITES[lang])


def test_unknown_mode_rejected_by_emit_runs():
    with pytest.raises(ValueError):
        _emit("en", "bogus")


def test_default_is_all():
    assert CL.DEFAULT_LINK_MODE == "all"
    assert M.build_parser().parse_args(["1"]).links == "all"
    para = _emit("en", CL.DEFAULT_LINK_MODE)
    doc = Document()
    p2 = doc.add_paragraph()
    CL.emit_runs(p2, [TextRun(TEXTS["en"])])  # sans argument
    assert _runs(p2) == _runs(para)


def test_argparse_rejects_unknown_mode(capsys):
    with pytest.raises(SystemExit) as exc:
        M.build_parser().parse_args(["1", "--links", "bogus"])
    assert exc.value.code == 2
    for mode in CL.LINK_MODES:
        assert M.build_parser().parse_args(["1", "--links", mode]).links == mode


def _docx_links(path):
    doc = Document(str(path))
    return sorted(
        doc.part.rels[h.get(f"{R}id")].target_ref
        for h in doc.element.body.iter(f"{W}hyperlink")
    )


@pytest.mark.parametrize("mode", ["statutes", "none"])
def test_report_links_on_success(tmp_path, mode):
    out, rep = tmp_path / "out.docx", tmp_path / "r.json"
    code = M.main(["20264", "--pdf-en", str(SAMPLES / "20264_en.pdf"), "--pdf-fr",
                   str(SAMPLES / "20264_fr.pdf"), "--output", str(out),
                   "--report", str(rep), "--links", mode])
    report = json.loads(rep.read_text())
    assert code == 0 and report["complete"] and report["links"] == mode
    links = _docx_links(out)
    assert not any("canlii" in u for u in links)
    style = Document(str(out)).styles[CL.PLAIN_CITATION_STYLE]
    assert style.font.color.rgb is None and style.font.underline is None
    if mode == "none":
        assert links == []
    else:
        assert any("justice.gc.ca" in u for u in links)


def test_report_links_default_on_success(tmp_path):
    out, rep = tmp_path / "out.docx", tmp_path / "r.json"
    code = M.main(["20264", "--pdf-en", str(SAMPLES / "20264_en.pdf"), "--pdf-fr",
                   str(SAMPLES / "20264_fr.pdf"), "--output", str(out), "--report", str(rep)])
    assert code == 0 and json.loads(rep.read_text())["links"] == "all"
    assert any("canlii" in u for u in _docx_links(out))


@pytest.mark.parametrize("mode", [None, "statutes", "none"])
def test_report_links_on_failure(tmp_path, mode):
    rep = tmp_path / "r.json"
    argv = ["1", "--pdf-en", "missing.pdf", "--pdf-fr", "missing.pdf", "--report", str(rep)]
    if mode:
        argv += ["--links", mode]
    assert M.main(argv) == 1
    assert json.loads(rep.read_text())["links"] == (mode or "all")
