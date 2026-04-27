# Treatment Plan PDF to Anonymized TXT Pipeline

This project runs a Docker container that watches `TreatmentPlanPDFs/` and, every 5 minutes, processes new or changed PDF files into anonymized text plus constraint-review reports.

The container:

1. Scans `TreatmentPlanPDFs/` for new or changed `.pdf` files.
2. Extracts readable text with PyMuPDF.
3. Anonymizes patient/staff identifiers into placeholders such as `<PERSON>`, `<ID>`, and `<ORGANIZATION>`.
4. Writes anonymized `.txt` files into `TreatmentPlanAnonymizedOutputs/`.
5. Extracts constraints from the anonymized `.txt` files and refreshes `constraints_review.xlsx`.
6. Refreshes `constraints_and_anonymization_overview.docx` with per-file constraints and anonymization summaries.

Source PDFs are **not deleted**.

## Folder Structure

```text
TreatmentPlanAnonymization/
├── TreatmentPlanPDFs/                  # Drop treatment plan PDFs here
├── TreatmentPlanAnonymizedOutputs/     # Generated anonymized TXT + reports
│   ├── <plan>.txt
│   ├── constraints_review.xlsx
│   ├── constraints_and_anonymization_overview.docx
│   └── .state/                         # Docker watcher state
├── watch_treatment_plan_pipeline.py
├── export_constraints_to_excel.py
├── create_constraints_overview_docx.py
├── Dockerfile
├── docker-compose.yml
└── requirements.txt
```

## Run the Watcher

Build and start the container:

```bash
docker compose up --build
```

The service polls every 300 seconds (5 minutes). To stop it:

```bash
docker compose down
```

## One-Time Run

To process the current PDFs once and exit:

```bash
RUN_ONCE=true docker compose up --build
```

If your shell does not pass environment variables through Compose as expected, edit `docker-compose.yml` and set:

```yaml
RUN_ONCE: "true"
```

## Inputs and Outputs

### Inputs

- `TreatmentPlanPDFs/*.pdf`: source treatment plan PDFs.

### Outputs

All generated outputs are written to `TreatmentPlanAnonymizedOutputs/`:

- `*.txt`: newly anonymized treatment plan text files.
- `constraints_review.xlsx`: consolidated constraints table.
  - `Summary` is the first tab.
  - `Constraints` includes constraint, comparator, goal, current value, evaluated status, confidence, flags, and raw row text.
  - Green = within goal.
  - Orange = in goal range.
  - Red = out of constraint.
  - Low confidence rows are flagged.
- `constraints_and_anonymization_overview.docx`: high-level per-file summaries for constraints and anonymization confidence.

## Configuration

The Docker service is configured in `docker-compose.yml`.

Useful environment variables:

| Variable | Default | Purpose |
|---|---:|---|
| `INPUT_DIR` | `/data/TreatmentPlanPDFs` | PDF input directory inside the container |
| `TXT_OUT_DIR` | `/data/TreatmentPlanAnonymizedOutputs` | Generated TXT/report output directory |
| `STATE_DIR` | `/data/TreatmentPlanAnonymizedOutputs/.state` | Processed PDF state directory |
| `POLL_SECONDS` | `300` | Watcher polling interval |
| `RUN_ONCE` | `false` | Run one cycle and exit |
| `CONSTRAINT_CONFIDENCE_THRESHOLD` | `0.90` | Flag constraints below this confidence |

## Local CLI Usage

Install dependencies:

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
```

Run the full watcher once without Docker:

```bash
RUN_ONCE=true .venv/bin/python watch_treatment_plan_pipeline.py
```

Regenerate only the constraints workbook:

```bash
.venv/bin/python export_constraints_to_excel.py
```

Regenerate only the Word overview:

```bash
.venv/bin/python create_constraints_overview_docx.py
```

## Review Notes

The anonymization confidence in the DOCX is derived from a built-in PII leak heuristic. A score of `1.00` means no configured leak heuristic fired, but it is not a formal guarantee that all PHI has been removed. Manual review is still recommended before using outputs in downstream datasets.
