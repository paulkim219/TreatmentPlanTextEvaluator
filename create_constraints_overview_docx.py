#!/usr/bin/env python3
"""Create a Word overview of constraints extracted from anonymized TXT files."""

from __future__ import annotations

import argparse
import re
from collections import defaultdict
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches

import export_constraints_to_excel as constraints


EMAIL = re.compile(r"\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b", re.I)
PHONE = re.compile(r"(?<!\d)(?:\+?1[\s\-.]?)?(?:\(?\d{3}\)?[\s\-.]?)\d{3}[\s\-.]?\d{4}(?!\d)")
LONG_DIGITS = re.compile(r"(?<!\d)\d{9,15}(?!\d)")
COMMA_NAME = re.compile(r"\b[A-Z][A-Za-z'\-]+,\s*[A-Z][A-Za-z'\-]+(?:\s+[A-Z][A-Za-z'\-]+)?\b")


def anonymization_confidence(pii_leak_score: float | None) -> float:
    if pii_leak_score is None:
        return 0.0
    return max(0.0, min(1.0, 1.0 - (pii_leak_score / 10.0)))


def leak_score(text: str) -> float:
    score = 0.0
    if EMAIL.search(text):
        score += 3.0
    if PHONE.search(text):
        score += 3.0
    if LONG_DIGITS.search(text):
        score += 1.0
    if re.search(r"\bMRN\s*:\s*\d", text, re.I):
        score += 2.0
    if re.search(r"\bPlan UID\s*:\s*\d", text, re.I):
        score += 2.0
    if COMMA_NAME.search(text):
        score += 2.0
    return score


def add_summary_table(document: Document, title: str, counts: dict[str, int | float | str]) -> None:
    document.add_heading(title, level=2)
    table = document.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    hdr[0].text = "Metric"
    hdr[1].text = "Value"
    for metric, value in counts.items():
        cells = table.add_row().cells
        cells[0].text = str(metric)
        cells[1].text = str(value)


def row_counts(rows: list[constraints.ConstraintRow], threshold: float) -> dict[str, int | float]:
    return {
        "total_rows": len(rows),
        "confidence_threshold": threshold,
        "flagged_rows": sum(1 for r in rows if r.confidence < threshold),
        "within_goal_green": sum(1 for r in rows if r.evaluated_status == "within goal"),
        "in_goal_range_orange": sum(1 for r in rows if r.evaluated_status == "in goal range"),
        "out_of_constraint": sum(1 for r in rows if r.evaluated_status == "out of constraint"),
        "unable_to_compare": sum(1 for r in rows if r.evaluated_status == "unable to compare"),
    }


def per_file_counts(
    rows: list[constraints.ConstraintRow],
    threshold: float,
    pii_leak_score: float,
) -> dict[str, int | float | str]:
    counts: dict[str, int | float | str] = dict(row_counts(rows, threshold))
    anon_conf = anonymization_confidence(pii_leak_score)
    counts.update(
        {
            "anonymization_confidence": f"{anon_conf:.2f}",
            "anonymization_flag": "FLAG" if pii_leak_score > 0 else "",
            "pii_leak_score": pii_leak_score,
            "anonymization_method": "PyMuPDF text extraction + rule-based TXT anonymization",
        }
    )
    return counts


def corpus_counts(
    rows: list[constraints.ConstraintRow],
    threshold: float,
    leak_scores_by_txt: dict[str, float],
) -> dict[str, int | float | str]:
    counts: dict[str, int | float | str] = dict(row_counts(rows, threshold))
    confs = [anonymization_confidence(score) for score in leak_scores_by_txt.values()]
    leak_flags = [name for name, score in leak_scores_by_txt.items() if score > 0]
    counts.update(
        {
            "anonymization_files": len(leak_scores_by_txt),
            "anonymization_avg_confidence": f"{(sum(confs) / len(confs)):.2f}" if confs else "missing",
            "anonymization_flagged_files": len(leak_flags),
        }
    )
    return counts


def add_pdf_section(
    document: Document,
    source_txt: str,
    rows: list[constraints.ConstraintRow],
    threshold: float,
    pii_leak_score: float,
) -> None:
    document.add_heading(source_txt, level=2)
    add_summary_table(document, "High-Level Overview", per_file_counts(rows, threshold, pii_leak_score))

    flagged = [r for r in rows if r.confidence < threshold]
    out = [r for r in rows if r.evaluated_status == "out of constraint"]
    anon_flag = pii_leak_score > 0
    if not flagged and not out and not anon_flag:
        document.add_paragraph("No low-confidence, out-of-constraint, or anonymization-flag rows were detected.")
        return

    if anon_flag:
        document.add_heading("Anonymization Needs Review", level=3)
        document.add_paragraph(
            f"PII leak heuristic score: {pii_leak_score:.2f}; "
            f"anonymization confidence: {anonymization_confidence(pii_leak_score):.2f}."
        )

    if not flagged and not out:
        return

    document.add_heading("Constraint Rows Needing Review", level=3)
    table = document.add_table(rows=1, cols=8)
    table.style = "Table Grid"
    headers = ["Priority", "Constraint", "Comparator", "Goal", "Current", "Status", "Confidence", "Notes"]
    for cell, header in zip(table.rows[0].cells, headers, strict=True):
        cell.text = header

    seen: set[tuple[int, str, str, str]] = set()
    for row in flagged + out:
        key = (row.priority, row.constraint, row.goal, row.current_value)
        if key in seen:
            continue
        seen.add(key)
        cells = table.add_row().cells
        cells[0].text = str(row.priority)
        cells[1].text = row.constraint
        cells[2].text = row.comparator
        cells[3].text = row.goal
        cells[4].text = row.current_value
        cells[5].text = row.evaluated_status
        cells[6].text = f"{row.confidence:.2f}"
        cells[7].text = row.notes


def main_for_paths(input_dir: Path, output: Path, threshold: float) -> None:
    all_rows: list[constraints.ConstraintRow] = []
    rows_by_txt: dict[str, list[constraints.ConstraintRow]] = defaultdict(list)
    leak_scores_by_txt: dict[str, float] = {}
    for txt_path in sorted(input_dir.glob("*.txt")):
        rows = constraints.extract_rows(txt_path, threshold)
        rows_by_txt[txt_path.name].extend(rows)
        all_rows.extend(rows)
        leak_scores_by_txt[txt_path.name] = leak_score(txt_path.read_text(encoding="utf-8", errors="replace"))

    document = Document()
    section = document.sections[0]
    section.left_margin = Inches(0.6)
    section.right_margin = Inches(0.6)

    title = document.add_heading("Treatment Plan Constraints and Anonymization Overview", level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    document.add_paragraph(
        "Overview of constraints extracted from anonymized treatment-plan TXT files. "
        "Green = within goal, orange = in goal range, red = out of constraint; "
        "rows below the confidence threshold are flagged for review. "
        "Anonymization confidence is derived from a built-in PII leak heuristic."
    )

    add_summary_table(
        document,
        "Corpus Summary",
        corpus_counts(all_rows, threshold, leak_scores_by_txt),
    )

    document.add_heading("Per-PDF / TXT Overview", level=1)
    for source_txt in sorted(rows_by_txt):
        add_pdf_section(document, source_txt, rows_by_txt[source_txt], threshold, leak_scores_by_txt[source_txt])

    output.parent.mkdir(parents=True, exist_ok=True)
    document.save(output)
    print(f"Wrote overview document to {output}")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input-dir", type=Path, default=Path("TreatmentPlanAnonymizedOutputs"))
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("TreatmentPlanAnonymizedOutputs/constraints_and_anonymization_overview.docx"),
    )
    parser.add_argument("--threshold", type=float, default=constraints.DEFAULT_THRESHOLD)
    args = parser.parse_args()
    main_for_paths(args.input_dir, args.output, args.threshold)


if __name__ == "__main__":
    main()
