#!/usr/bin/env python3
"""Export treatment-plan constraint rows from anonymized TXT files to Excel.

The generated TXT files contain linearized versions of the treatment plan
constraint table. This script extracts rows from sections headed "... Constraints",
parses the comparator / goal / current value, evaluates the current value, and
writes a single .xlsx workbook for review.
"""

from __future__ import annotations

import argparse
import re
from dataclasses import dataclass, asdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


DEFAULT_THRESHOLD = 0.90
OPERATOR_PATTERNS: list[tuple[str, str]] = [
    ("≤", r"≤|<="),
    ("≥", r"≥|>="),
    ("<", r"<"),
    (">", r">"),
    ("=", r"="),
]

VALUE_PAT = re.compile(r"[-+]?\d+(?:\.\d+)?\s*(?:cGy|Gy|cc|cm|mm|mL|%|MU)?", re.I)
GOAL_AT_END = re.compile(
    r"(?P<goal>[-+]?\d+(?:\.\d+)?(?:\s*-\s*[-+]?\d+(?:\.\d+)?)?\s*(?:cGy|Gy|cc|cm|mm|mL|%|MU)?)\s*$",
    re.I,
)
CURRENT_AT_END = re.compile(
    r"(?P<current>[-+]?\d+(?:\.\d+)?\s*(?:cGy|Gy|cc|cm|mm|mL|%|MU)?)\s*$",
    re.I,
)
CONSTRAINT_METRIC = re.compile(
    r"(?<!\w)(?:V100%|V\d+(?:\.\d+)?(?:cGy|Gy|%)?|D0\.035cc|D\d+(?:\.\d+)?%?|D\d+(?:\.\d+)?cc|Max|Mean|Min)(?!\w)",
    re.I,
)
ROW_START = re.compile(r"^\s*(?P<priority>\d{1,3})\s+(?P<body>.+\S)\s*$")
HEADER_LINE = re.compile(r"\bPriority\b.*\bConstraint\b.*\bGoal\b", re.I)
SECTION_STOP = re.compile(
    r"\b(?:DVH|Plan Data|Dose Statistics|Dose Volume|Structures|Fields|Approvals|Plan Metrics)\b",
    re.I,
)
CONSTRAINT_HEADING = re.compile(r"\bConstraints\b", re.I)


@dataclass
class ConstraintRow:
    source_txt: str
    section: str
    priority: int
    constraint: str
    comparator: str
    goal: str
    current_value: str
    evaluated_status: str
    confidence: float
    flag: str
    notes: str
    raw_row: str


def normalize(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").replace("\xa0", " ")).strip()


def extract_operator(text: str) -> str | None:
    compact = (text or "").replace(" ", "")
    for op, pat in OPERATOR_PATTERNS:
        if re.search(pat, compact):
            return op
    return None


def parse_number_with_unit(text: str) -> tuple[float, str | None] | None:
    m = re.search(r"([-+]?\d+(?:\.\d+)?)\s*([a-zA-Z%]+)?", normalize(text))
    if not m:
        return None
    unit = (m.group(2) or "").strip() or None
    return float(m.group(1)), unit


def parse_goal(text: str) -> tuple[float | None, float | None, str | None]:
    t = normalize(text)
    m = re.search(r"([-+]?\d+(?:\.\d+)?)\s*-\s*([-+]?\d+(?:\.\d+)?)\s*([a-zA-Z%]+)?", t)
    if m:
        return float(m.group(1)), float(m.group(2)), (m.group(3) or "").strip() or None
    parsed = parse_number_with_unit(t)
    if parsed is None:
        return None, None, None
    v, unit = parsed
    return v, v, unit


def suspicious_goal_range(goal_text: str) -> str | None:
    """Return a review note when a range likely lost an OCR/extraction digit.

    Example: ``4500-480`` in the anonymized txt can mean the original table had
    ``4500-4800cGy`` but the final ``0cGy`` wrapped onto a continuation line.
    Normal reversed clinical ranges such as ``100-98%`` should not be penalized.
    """
    t = normalize(goal_text)
    m = re.search(r"(?P<a>\d+(?:\.\d+)?)\s*-\s*(?P<b>\d+(?:\.\d+)?)\s*(?P<unit>[a-zA-Z%]+)?", t)
    if not m:
        return None
    a_s = m.group("a")
    b_s = m.group("b")
    a = float(a_s)
    b = float(b_s)
    if a <= b:
        return None
    a_digits = len(a_s.split(".", 1)[0])
    b_digits = len(b_s.split(".", 1)[0])
    unit = (m.group("unit") or "").lower()
    large_unit = unit in {"cgy", "gy", "cc", "mu", ""}
    if large_unit and (a_digits - b_digits >= 1) and (a / max(b, 1.0) >= 5):
        return "suspicious descending goal range; possible missing digit or wrapped unit"
    return None


def within_constraint(op: str | None, goal_text: str, current_text: str) -> str:
    lo, hi, goal_unit = parse_goal(goal_text)
    cur = parse_number_with_unit(current_text)
    if op is None or cur is None or lo is None or hi is None:
        return "unable to compare"
    val, cur_unit = cur
    if goal_unit and cur_unit and goal_unit.lower() != cur_unit.lower():
        return "unable to compare"

    if lo == hi:
        if op == "≤":
            return "within goal" if val <= lo else "out of constraint"
        elif op == "≥":
            return "within goal" if val >= lo else "out of constraint"
        elif op == "<":
            return "within goal" if val < lo else "out of constraint"
        elif op == ">":
            return "within goal" if val > lo else "out of constraint"
        elif op == "=":
            return "within goal" if val == lo else "out of constraint"
    else:
        lower, upper = sorted((lo, hi))
        if op == "≤":
            if lower <= val <= upper:
                return "in goal range"
            if val <= lower:
                return "within goal"
            return "out of constraint"
        elif op == "≥":
            if lower <= val <= upper:
                return "in goal range"
            if val >= upper:
                return "within goal"
            return "out of constraint"

    return "unable to compare"


def line_looks_like_continuation(line: str) -> bool:
    t = normalize(line)
    if extract_operator(t):
        return True
    if not t or HEADER_LINE.search(t):
        return False
    if SECTION_STOP.search(t):
        return False
    if ROW_START.match(line):
        return False
    # Protocol/reference fragments often belong to the row but are not fields.
    return bool(re.search(r"\(|\)|[A-Za-z0-9]", t))


def constraint_sections(lines: list[str]) -> list[tuple[str, list[str]]]:
    sections: list[tuple[str, list[str]]] = []
    current_name = ""
    current_lines: list[str] = []
    in_section = False

    for line in lines:
        t = normalize(line)
        if CONSTRAINT_HEADING.search(t):
            if in_section and current_lines:
                sections.append((current_name, current_lines))
            current_name = t
            current_lines = []
            in_section = True
            continue

        if in_section and SECTION_STOP.search(t):
            if current_lines:
                sections.append((current_name, current_lines))
            current_name = ""
            current_lines = []
            in_section = False
            continue

        if in_section:
            current_lines.append(line.rstrip("\n"))

    if in_section and current_lines:
        sections.append((current_name, current_lines))
    return sections


def candidate_row_blocks(section_lines: list[str]) -> list[tuple[int, str]]:
    blocks: list[tuple[int, str]] = []
    i = 0
    while i < len(section_lines):
        line = section_lines[i]
        m = ROW_START.match(line)
        if not m:
            i += 1
            continue
        priority = int(m.group("priority"))
        parts = [line]
        j = i + 1
        while j < len(section_lines):
            nxt = section_lines[j]
            if ROW_START.match(nxt) or HEADER_LINE.search(nxt) or SECTION_STOP.search(normalize(nxt)):
                break
            if line_looks_like_continuation(nxt):
                parts.append(nxt)
            j += 1
        blocks.append((priority, "\n".join(parts)))
        i = j
    return blocks


def extract_constraint_candidate(before_goal: str, comparator: str | None) -> str:
    text = normalize(before_goal)
    if comparator:
        text = normalize(re.split(r"≤|≥|<=|>=|<|>|=", text)[0])
    metric_matches = [m.group(0) for m in CONSTRAINT_METRIC.finditer(text)]
    if metric_matches:
        return metric_matches[-1]
    chunks = [c.strip() for c in re.split(r"\s{2,}", text) if c.strip()]
    if chunks:
        return chunks[-1]
    tokens = text.split()
    return " ".join(tokens[-2:]) if len(tokens) >= 2 else text


def parse_row(source_txt: str, section: str, priority: int, raw_block: str, threshold: float) -> ConstraintRow | None:
    lines = raw_block.splitlines()
    first = normalize(lines[0])
    body_match = ROW_START.match(lines[0])
    if not body_match:
        return None

    body = body_match.group("body")
    current_match = CURRENT_AT_END.search(body)
    if not current_match:
        return None
    current = normalize(current_match.group("current"))
    before_current = body[: current_match.start()].rstrip()

    goal_match = GOAL_AT_END.search(before_current)
    if not goal_match:
        return None
    goal = normalize(goal_match.group("goal"))
    before_goal = before_current[: goal_match.start()].rstrip()

    continuation = normalize(" ".join(lines[1:]))
    comparator = extract_operator(before_goal) or extract_operator(continuation) or ""
    constraint = extract_constraint_candidate(before_goal, comparator or None)
    status = within_constraint(comparator or None, goal, current)

    confidence = 1.0
    notes: list[str] = []
    if not comparator:
        confidence -= 0.25
        notes.append("missing comparator")
    elif not extract_operator(before_goal) and extract_operator(continuation):
        confidence -= 0.08
        notes.append("comparator found on continuation line")
    if parse_goal(goal)[0] is None:
        confidence -= 0.25
        notes.append("goal parse uncertain")
    suspicious_goal = suspicious_goal_range(goal)
    if suspicious_goal:
        confidence -= 0.30
        notes.append(suspicious_goal)
    if parse_number_with_unit(current) is None:
        confidence -= 0.25
        notes.append("current value parse uncertain")
    if status == "unable to compare":
        confidence -= 0.15
        notes.append("unable to compare")
    if len(constraint) < 2:
        confidence -= 0.10
        notes.append("short constraint text")
    if len(lines) > 1:
        confidence -= 0.02
    confidence = max(0.0, min(1.0, confidence))

    return ConstraintRow(
        source_txt=source_txt,
        section=section,
        priority=priority,
        constraint=constraint,
        comparator=comparator,
        goal=goal,
        current_value=current,
        evaluated_status=status,
        confidence=round(confidence, 3),
        flag="FLAG" if confidence < threshold else "",
        notes="; ".join(notes),
        raw_row=normalize(raw_block),
    )


def extract_rows(path: Path, threshold: float) -> list[ConstraintRow]:
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    rows: list[ConstraintRow] = []
    for section, section_lines in constraint_sections(lines):
        for priority, raw_block in candidate_row_blocks(section_lines):
            parsed = parse_row(path.name, section, priority, raw_block, threshold)
            if parsed is not None:
                rows.append(parsed)
    return rows


def write_workbook(rows: list[ConstraintRow], output: Path, threshold: float) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Constraints"
    headers = [
        "source_txt",
        "section",
        "priority",
        "constraint",
        "comparator",
        "goal",
        "current_value",
        "evaluated_status",
        "confidence",
        "flag",
        "notes",
        "raw_row",
    ]
    ws.append(headers)

    for row in rows:
        data = asdict(row)
        ws.append([data[h] for h in headers])

    header_fill = PatternFill("solid", fgColor="D9EAF7")
    low_fill = PatternFill("solid", fgColor="F8CBAD")
    bad_fill = PatternFill("solid", fgColor="FFC7CE")
    ok_fill = PatternFill("solid", fgColor="C6EFCE")
    range_fill = PatternFill("solid", fgColor="FCE4D6")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill

    conf_col = headers.index("confidence") + 1
    flag_col = headers.index("flag") + 1
    status_col = headers.index("evaluated_status") + 1
    for row_idx in range(2, ws.max_row + 1):
        conf = ws.cell(row_idx, conf_col).value or 0
        status = ws.cell(row_idx, status_col).value
        if conf < threshold:
            ws.cell(row_idx, flag_col).fill = low_fill
            ws.cell(row_idx, conf_col).fill = low_fill
        if status == "out of constraint":
            ws.cell(row_idx, status_col).fill = bad_fill
        elif status == "within goal":
            ws.cell(row_idx, status_col).fill = ok_fill
        elif status == "in goal range":
            ws.cell(row_idx, status_col).fill = range_fill

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    widths = {
        "A": 24,
        "B": 42,
        "C": 10,
        "D": 22,
        "E": 12,
        "F": 18,
        "G": 18,
        "H": 20,
        "I": 12,
        "J": 10,
        "K": 38,
        "L": 90,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    summary = wb.create_sheet("Summary")
    summary.append(["metric", "value"])
    summary.append(["total_rows", len(rows)])
    summary.append(["confidence_threshold", threshold])
    summary.append(["flagged_rows", sum(1 for r in rows if r.confidence < threshold)])
    summary.append(["within_goal_green", sum(1 for r in rows if r.evaluated_status == "within goal")])
    summary.append(["in_goal_range_orange", sum(1 for r in rows if r.evaluated_status == "in goal range")])
    summary.append(["out_of_constraint", sum(1 for r in rows if r.evaluated_status == "out of constraint")])
    summary.append(["unable_to_compare", sum(1 for r in rows if r.evaluated_status == "unable to compare")])
    for cell in summary[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
    summary.column_dimensions["A"].width = 28
    summary.column_dimensions["B"].width = 18

    # Put the high-level summary first so the workbook opens on the overview.
    wb._sheets.remove(summary)
    wb._sheets.insert(0, summary)

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input-dir", type=Path, default=Path("TreatmentPlanAnonymizedOutputs"))
    parser.add_argument("--output", type=Path, default=Path("TreatmentPlanAnonymizedOutputs/constraints_review.xlsx"))
    parser.add_argument("--threshold", type=float, default=DEFAULT_THRESHOLD)
    args = parser.parse_args()

    paths = sorted(p for p in args.input_dir.glob("*.txt") if p.is_file())
    rows: list[ConstraintRow] = []
    for path in paths:
        rows.extend(extract_rows(path, args.threshold))

    write_workbook(rows, args.output, args.threshold)
    print(f"Wrote {len(rows)} constraint rows to {args.output}")


if __name__ == "__main__":
    main()
