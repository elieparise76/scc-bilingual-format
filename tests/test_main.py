"""Contrat Docket : rapport JSON et codes de sortie de main.py."""

from __future__ import annotations

import json

import pytest

import audit
import main as M
from conftest import SAMPLES, pdf_pair


def _run(tmp_path, item, folder=SAMPLES):
    out = tmp_path / "out.docx"
    rep = tmp_path / "report.json"
    code = M.main([item, "--pdf-en", str(folder / f"{item}_en.pdf"), "--pdf-fr",
                   str(folder / f"{item}_fr.pdf"), "--output", str(out), "--report", str(rep)])
    return code, out, json.loads(rep.read_text())


def test_complete_run_writes_output_and_report(tmp_path):
    code, out, rep = _run(tmp_path, "20264")
    assert code == 0 and out.exists()
    assert rep["format_ok"] and rep["complete"]
    assert rep["paragraphs"] == {"en": 137, "fr": 137}
    assert rep["last_range_end"] == {"en": 137, "fr": 137}
    assert rep["output"] == str(out) and rep["missing"] == []
    assert set(rep) >= {"tool_commit", "opinions", "problems", "pages"}


def test_incomplete_run_writes_nothing(tmp_path, monkeypatch):
    real = audit.audit

    def lossy(*a, **k):
        r = real(*a, **k)
        r.missing.append(audit.Missing("en", 5, 3, "a b c"))
        r.complete = False
        return r

    monkeypatch.setattr(audit, "audit", lossy)
    code, out, rep = _run(tmp_path, "20264")
    assert code == 3 and not out.exists()
    assert rep["output"] is None and rep["missing"]


def test_old_format_exit_2(tmp_path):
    from conftest import CORPUS

    pdf_pair("18160")  # skip si le corpus est absent
    code, out, rep = _run(tmp_path, "18160", CORPUS)
    assert code == 2 and not out.exists() and rep["format_ok"] is False


def test_other_error_exit_1(tmp_path):
    rep = tmp_path / "r.json"
    code = M.main(["1", "--pdf-en", "missing.pdf", "--pdf-fr", "missing.pdf", "--report", str(rep)])
    assert code == 1 and json.loads(rep.read_text())["problems"]
