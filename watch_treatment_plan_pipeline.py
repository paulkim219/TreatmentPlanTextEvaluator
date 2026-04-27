#!/usr/bin/env python3
"""Watch TreatmentPlanPDFs/ and refresh anonymized TXT + reports.

Every polling cycle, this script detects new or changed PDFs, writes anonymized
TXT files, refreshes constraints_review.xlsx, and refreshes
constraints_and_anonymization_overview.docx.
"""

from __future__ import annotations

import json
import os
import re
import time
from pathlib import Path

import fitz

import create_constraints_overview_docx
import export_constraints_to_excel


INPUT_DIR = Path(os.getenv("INPUT_DIR", "TreatmentPlanPDFs"))
TXT_OUT_DIR = Path(os.getenv("TXT_OUT_DIR", "TreatmentPlanAnonymizedOutputs"))
STATE_DIR = Path(os.getenv("STATE_DIR")) if os.getenv("STATE_DIR") else TXT_OUT_DIR / ".state"
POLL_SECONDS = int(os.getenv("POLL_SECONDS", "300"))
RUN_ONCE = os.getenv("RUN_ONCE", "false").lower() in {"1", "true", "yes"}
CONSTRAINT_CONFIDENCE_THRESHOLD = float(os.getenv("CONSTRAINT_CONFIDENCE_THRESHOLD", "0.90"))
PIPELINE_VERSION = "pymupdf_txt_anonymizer_v2_plan_uid"

CONSTRAINTS_XLSX = TXT_OUT_DIR / "constraints_review.xlsx"
OVERVIEW_DOCX = TXT_OUT_DIR / "constraints_and_anonymization_overview.docx"
STATE_FILE = STATE_DIR / "processed_pdfs.json"

EMAIL = re.compile(r"\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b", re.I)
PHONE = re.compile(r"(?<!\d)(?:\+?1[\s\-.]?)?(?:\(?\d{3}\)?[\s\-.]?)\d{3}[\s\-.]?\d{4}(?!\d)")
LONG_DIGITS = re.compile(r"(?<!\d)\d{9,15}(?!\d)")
MRN_VALUE = re.compile(r"(\b(?:MRN|Medical Record(?: Number)?|Patient ID)\s*:?\s*)([A-Za-z0-9\- ]+)", re.I)
COMMA_NAME = re.compile(r"\b[A-Z][A-Za-z'\-]+,\s*[A-Z][A-Za-z'\-]+(?:\s+[A-Z][A-Za-z'\-]+)?\b")
FOOTER_LINE = re.compile(r"\bPrinted\b.*\bPage\s+\d+\s+of\s+\d+\b", re.I)
PLAN_UID_LINE = re.compile(r"^(.*\bPlan UID\s*:\s*).*$", re.I)
PLAN_UID_CONTINUATION = re.compile(r"^\s*\d+(?:\.\d+)*\s*$")


def output_name_for_pdf(pdf_path: Path) -> str:
    return f"{pdf_path.stem.replace(' ', '_')}.txt"


def pdf_signature(pdf_path: Path) -> dict[str, int | str]:
    stat = pdf_path.stat()
    return {"size": stat.st_size, "mtime_ns": stat.st_mtime_ns, "pipeline_version": PIPELINE_VERSION}


def load_state() -> dict[str, dict[str, int | str]]:
    if not STATE_FILE.is_file():
        return {}
    try:
        return json.loads(STATE_FILE.read_text(encoding="utf-8"))
    except json.JSONDecodeError:
        return {}


def save_state(state: dict[str, dict[str, int | str]]) -> None:
    STATE_DIR.mkdir(parents=True, exist_ok=True)
    STATE_FILE.write_text(json.dumps(state, indent=2, sort_keys=True), encoding="utf-8")


def extract_sorted_text(pdf_path: Path) -> str:
    doc = fitz.open(pdf_path)
    try:
        return "\n".join(doc.load_page(i).get_text("text", sort=True) for i in range(doc.page_count))
    finally:
        doc.close()


def anonymize_plan_uid(text: str) -> str:
    lines = text.splitlines()
    out: list[str] = []
    skip_uid_continuation = False
    for line in lines:
        if skip_uid_continuation and PLAN_UID_CONTINUATION.match(line):
            continue
        skip_uid_continuation = False

        match = PLAN_UID_LINE.match(line)
        if match:
            out.append(f"{match.group(1)}<ID>")
            skip_uid_continuation = True
            continue
        out.append(line)
    return "\n".join(out)


def anonymize_text(text: str) -> str:
    t = anonymize_plan_uid(text)
    t = EMAIL.sub("<EMAIL_ADDRESS>", t)
    t = PHONE.sub("<PHONE_NUMBER>", t)
    t = LONG_DIGITS.sub("<ID>", t)
    t = MRN_VALUE.sub(lambda m: f"{m.group(1)}<ID>", t)
    t = COMMA_NAME.sub("<PERSON>", t)

    label_to_placeholder = {
        "Patient Name": "<PERSON>",
        "Name": "<PERSON>",
        "Physician": "<PERSON>",
        "Doctor": "<PERSON>",
        "Provider": "<PERSON>",
        "Oncologist": "<PERSON>",
        "Nurse": "<PERSON>",
        "RN": "<PERSON>",
        "Therapist": "<PERSON>",
        "Hospital": "<ORGANIZATION>",
    }
    labels = "|".join(re.escape(k) for k in sorted(label_to_placeholder, key=len, reverse=True))
    inline_label = re.compile(rf"(?im)^(\s*(?:{labels})\s*:\s*)(.+?)\s*$")

    def repl_label(match: re.Match[str]) -> str:
        label = match.group(1).split(":", 1)[0].strip()
        return f"{match.group(1)}{label_to_placeholder.get(label, '<PERSON>')}"

    t = inline_label.sub(repl_label, t)
    lines = t.splitlines()
    sensitive_previous = re.compile(
        r"^\s*(?:Name|Patient Name|Physician|Doctor|Provider|Oncologist|Nurse|RN|Therapist|Hospital|MRN)\s*:?\s*$",
        re.I,
    )
    for i in range(1, len(lines)):
        prev = lines[i - 1].strip()
        cur = lines[i].strip()
        if not cur or not sensitive_previous.match(prev):
            continue
        if re.search(r"\b(?:Dose|Plan|Course|Constraint|Template|Gy|cGy|%)\b", cur, re.I):
            continue
        if re.search(r"hospital", prev, re.I):
            lines[i] = "<ORGANIZATION>"
        elif re.search(r"mrn", prev, re.I):
            lines[i] = "<ID>"
        else:
            lines[i] = "<PERSON>"
    return "\n".join(line for line in lines if not FOOTER_LINE.search(line))


def process_pdf(pdf_path: Path) -> Path:
    TXT_OUT_DIR.mkdir(parents=True, exist_ok=True)
    out_path = TXT_OUT_DIR / output_name_for_pdf(pdf_path)
    anonymized = anonymize_text(extract_sorted_text(pdf_path))
    out_path.write_text(anonymized, encoding="utf-8")
    return out_path


def refresh_reports() -> None:
    rows: list[export_constraints_to_excel.ConstraintRow] = []
    for txt_path in sorted(TXT_OUT_DIR.glob("*.txt")):
        rows.extend(export_constraints_to_excel.extract_rows(txt_path, CONSTRAINT_CONFIDENCE_THRESHOLD))
    export_constraints_to_excel.write_workbook(rows, CONSTRAINTS_XLSX, CONSTRAINT_CONFIDENCE_THRESHOLD)

    create_constraints_overview_docx.main_for_paths(
        input_dir=TXT_OUT_DIR,
        output=OVERVIEW_DOCX,
        threshold=CONSTRAINT_CONFIDENCE_THRESHOLD,
    )


def run_cycle() -> None:
    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    TXT_OUT_DIR.mkdir(parents=True, exist_ok=True)
    STATE_DIR.mkdir(parents=True, exist_ok=True)

    state = load_state()
    pdf_paths = sorted(INPUT_DIR.glob("*.pdf"))
    changed: list[Path] = []
    for pdf_path in pdf_paths:
        sig = pdf_signature(pdf_path)
        key = str(pdf_path.resolve())
        expected_txt = TXT_OUT_DIR / output_name_for_pdf(pdf_path)
        if state.get(key) != sig or not expected_txt.is_file():
            print(f"[pipeline] processing {pdf_path.name}", flush=True)
            process_pdf(pdf_path)
            state[key] = sig
            changed.append(pdf_path)

    if changed or not CONSTRAINTS_XLSX.exists() or not OVERVIEW_DOCX.exists():
        refresh_reports()
        save_state(state)
        print(
            f"[pipeline] refreshed {CONSTRAINTS_XLSX.name} and {OVERVIEW_DOCX.name}",
            flush=True,
        )
    else:
        print("[pipeline] no new or changed PDFs", flush=True)


def main() -> None:
    while True:
        run_cycle()
        if RUN_ONCE:
            return
        time.sleep(POLL_SECONDS)


if __name__ == "__main__":
    main()
