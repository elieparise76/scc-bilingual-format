"""Phase 5 — CLI.

Orchestre le pipeline complet :
    ref → (résolution) → fetch → parse (×2) → align → render

`ref` accepte un item ID Lexum numérique (ex. '20264') ou une référence neutre
(ex. '2024 SCC 5' / '2024 CSC 5'). La résolution se fait via citation.py.
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import signal
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import List, Optional, Tuple

import audit
from aligner import align
from converter import DEFAULT_TIMEOUT, ConversionError, convert_docx_to_pdf, pdf_page_count
from citation import CitationError, resolve_item_id
from fetcher import fetch_pdfs, fetch_pdfs_from_files
from models import AlignedSection, Decision
from parser import parse_pdf
from citation_link import DEFAULT_LINK_MODE, LINK_MODES
from renderer import DocMetadata, render_docx

# Codes de sortie (contrat avec Docket, voir CLAUDE.md « Rapport et codes de sortie »).
EXIT_OK = 0          # écrit et complet
EXIT_ERROR = 1       # toute autre erreur
EXIT_FORMAT = 2      # pas le nouveau format (rien n'est écrit)
EXIT_INCOMPLETE = 3  # du texte manque (rien n'est écrit)
EXIT_CONVERSION = 4  # conversion .docx → PDF échouée (rien n'est écrit)


def default_output_name(item_id: str | int) -> str:
    """'20264' → 'scc_20264_bilingue.docx'."""
    return f"scc_{item_id}_bilingue.docx"


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="Génère un .docx bilingue d'une décision de la Cour suprême du Canada."
    )
    p.add_argument(
        "ref",
        help=(
            'Item ID Lexum (ex. "20264") ou référence neutre (ex. "2024 SCC 5" / '
            '"2024 CSC 5"). L\'item ID est visible dans l\'URL '
            "decisions.scc-csc.ca/.../item/<ID>/index.do."
        ),
    )
    p.add_argument(
        "--lang-order",
        choices=["fr", "en"],
        default="en",
        help="Langue affichée à gauche (défaut: en).",
    )
    p.add_argument(
        "--output",
        help=(
            "Fichier de sortie (défaut: scc_<item_id>_bilingue.docx). Extension "
            ".pdf → le .docx est converti par LibreOffice headless."
        ),
    )
    p.add_argument(
        "--soffice",
        help=(
            "Chemin de soffice pour la sortie .pdf (défaut: /opt/homebrew/bin/soffice, "
            "sinon /Applications/LibreOffice.app/Contents/MacOS/soffice)."
        ),
    )
    p.add_argument(
        "--pdf-en",
        help="Fallback : chemin local du PDF anglais (court-circuite le fetcher).",
    )
    p.add_argument(
        "--pdf-fr",
        help="Fallback : chemin local du PDF français (court-circuite le fetcher).",
    )
    p.add_argument(
        "--links",
        choices=LINK_MODES,
        default=DEFAULT_LINK_MODE,
        help=(
            "Citations transformées en hyperliens : all = références neutres (CanLII) "
            "et lois (Justice Canada) ; statutes = lois seulement ; none = aucun lien "
            "(défaut: all). Le texte est identique dans les trois modes."
        ),
    )
    p.add_argument(
        "--report",
        help="Écrit un rapport JSON (toujours, même en cas d'échec) à ce chemin.",
    )
    return p


def tool_commit() -> Optional[str]:
    """SHA git de l'outil (pour le rapport), ou None."""
    try:
        out = subprocess.run(
            ["git", "rev-parse", "HEAD"],
            cwd=os.path.dirname(os.path.abspath(__file__)),
            capture_output=True, text=True, timeout=10,
        )
        sha = out.stdout.strip()
        return sha if out.returncode == 0 and sha else None
    except (OSError, subprocess.SubprocessError):
        return None


def new_report(links: str = DEFAULT_LINK_MODE) -> dict:
    """Rapport vide au format du contrat Docket (rempli au fil du traitement) ;
    `links` = mode de liens employé (option `--links`)."""
    return {
        "tool_commit": tool_commit(),
        "format_ok": False,
        "complete": False,
        "paragraphs": {"en": 0, "fr": 0},
        "last_range_end": {"en": None, "fr": None},
        "opinions": [],
        "missing": [],
        "problems": [],
        "output": None,
        "pages": None,
        "links": links,
    }


def build_metadata(dec_en: Decision, dec_fr: Decision, lang_order: str = "en") -> DocMetadata:
    return DocMetadata(
        title_fr=dec_fr.title,
        title_en=dec_en.title,
        citation_fr=dec_fr.neutral_citation,
        citation_en=dec_en.neutral_citation,
        hearing_fr=dec_fr.hearing_date,
        hearing_en=dec_en.hearing_date,
        date_fr=dec_fr.decision_date,
        date_en=dec_en.decision_date,
        appeal_fr=dec_fr.appeal_from,
        appeal_en=dec_en.appeal_from,
        catchwords_fr=dec_fr.catchwords,
        catchwords_en=dec_en.catchwords,
        held_fr=dec_fr.held,
        held_en=dec_en.held,
        parties_fr=dec_fr.parties,
        parties_en=dec_en.parties,
        coram_fr=dec_fr.coram,
        coram_en=dec_en.coram,
        docket_fr=dec_fr.docket,
        docket_en=dec_en.docket,
        lang_order=lang_order,
    )


def write_docx(
    sections: List[AlignedSection],
    dec_en: Decision,
    dec_fr: Decision,
    path: str,
    lang_order: str = "en",
    links: str = DEFAULT_LINK_MODE,
) -> str:
    """Rend le .docx à `path` et renvoie le chemin écrit."""
    return render_docx(sections, build_metadata(dec_en, dec_fr, lang_order), path, links)


def finalize_output(
    docx_path: str, output_path: str, report: dict, *,
    soffice: Optional[str] = None, timeout: float = DEFAULT_TIMEOUT,
) -> str:
    """Livre le .docx **vérifié** à son emplacement final ; renvoie le chemin écrit.

    Sortie `.pdf` : le .docx audité est converti par LibreOffice headless sous un
    nom temporaire voisin, puis renommé (`os.replace`, atomique) en dernier ;
    `report["pages"]` reçoit le nombre de pages. Appelée seulement quand l'audit
    est complet, si bien qu'aucun fichier de sortie n'existe pour un autre code
    que 0.

    Raises:
        ConversionError: la conversion LibreOffice a échoué (→ code de sortie 4).
    """
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    if out.suffix.lower() != ".pdf":
        shutil.move(docx_path, str(out))
        return str(out)
    staging = out.with_name(f".{out.name}.part.pdf")
    try:
        convert_docx_to_pdf(Path(docx_path), staging, soffice=soffice, timeout=timeout)
        report["pages"] = pdf_page_count(staging)
        os.replace(staging, out)
    finally:
        if staging.exists():
            staging.unlink()
    return str(out)


def run(args: argparse.Namespace, report: dict) -> int:
    """Pipeline complet ; remplit `report` au fil de l'eau ; renvoie le code de sortie."""
    ref = args.ref.strip()
    if ref.isdigit():
        item_id: int | str = ref
    else:
        try:
            item_id = resolve_item_id(ref)
            print(f"Référence {ref!r} → item ID {item_id}")
        except CitationError as exc:
            report["problems"].append(f"Could not resolve {ref!r}: {exc}")
            return EXIT_ERROR

    if args.pdf_en and args.pdf_fr:
        pdf_en, pdf_fr = fetch_pdfs_from_files(args.pdf_en, args.pdf_fr)
    else:
        pdf_en, pdf_fr = fetch_pdfs(item_id)

    dec_en = parse_pdf(pdf_en)
    dec_fr = parse_pdf(pdf_fr)

    # Format : une couverture lisible en entier, sinon rien n'est écrit.
    result = audit.format_result(dec_en, dec_fr)
    report.update(_result_fields(result))
    if not result.format_ok:
        return EXIT_FORMAT

    sections = align(decision_fr=dec_fr, decision_en=dec_en)
    output_path = args.output or default_output_name(item_id)

    with tempfile.TemporaryDirectory(prefix="scc_bilingual_") as tmp:
        docx_path = write_docx(
            sections, dec_en, dec_fr, os.path.join(tmp, "document.docx"), args.lang_order,
            getattr(args, "links", DEFAULT_LINK_MODE),
        )
        # Intégralité : texte officiel ↔ texte gardé ↔ .docx relu.
        result = audit.audit(pdf_en, pdf_fr, dec_en, dec_fr, docx_path)
        report.update(_result_fields(result))
        if not result.complete:
            return EXIT_INCOMPLETE
        try:
            report["output"] = finalize_output(
                docx_path, output_path, report, soffice=getattr(args, "soffice", None)
            )
        except ConversionError as exc:
            report["problems"].append(f"PDF conversion failed: {exc}")
            return EXIT_CONVERSION
    return EXIT_OK


def _result_fields(result: "audit.AuditResult") -> dict:
    d = result.to_dict()
    return {k: d[k] for k in (
        "format_ok", "complete", "paragraphs", "last_range_end", "opinions", "missing", "problems"
    )}


def write_report(path: str, report: dict) -> None:
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(report, fh, ensure_ascii=False, indent=2)


def _stop_on_sigterm(signum, frame) -> None:
    """SIGTERM (délai de Docket) → SystemExit : les blocs `finally` tournent, dont
    celui du converter qui tue LibreOffice (lancé dans sa propre session, hors
    d'atteinte d'un kill du groupe de Python). Sans cela, soffice survivrait."""
    raise SystemExit(128 + signum)


def main(argv: list[str] | None = None) -> int:
    signal.signal(signal.SIGTERM, _stop_on_sigterm)
    args = build_parser().parse_args(argv)
    report = new_report(args.links)
    try:
        code = run(args, report)
    except Exception as exc:  # noqa: BLE001 — le rapport doit être écrit quoi qu'il arrive
        report["problems"].append(f"Unexpected error: {type(exc).__name__}: {exc}")
        code = EXIT_ERROR
    if code != EXIT_OK:
        report["output"] = None
    if args.report:
        write_report(args.report, report)

    if code == EXIT_OK:
        pages = report.get("pages")
        print(f"Document généré : {report['output']}" + (f" ({pages} pages)" if pages else ""))
    elif code == EXIT_FORMAT:
        print("Format non reconnu (couverture illisible) : rien n'est écrit.", file=sys.stderr)
    elif code == EXIT_INCOMPLETE:
        print("Texte incomplet : rien n'est écrit.", file=sys.stderr)
    elif code == EXIT_CONVERSION:
        print("Conversion PDF échouée : rien n'est écrit.", file=sys.stderr)
    for p in report["problems"][:20]:
        print(f"  - {p}", file=sys.stderr)
    return code


if __name__ == "__main__":
    sys.exit(main())
