# ESG assurance signing date extraction

This repository stores the finalized local workflow for extracting 2024 ESG /
sustainability assurance statement signing dates from Chinese PDF reports.

The workflow is designed for local execution. It does not call external APIs.

## Final 2024 Workflow

1. Run the extraction / rendering programs for the target production batches.
2. Complete visual review for P1-P5 and stage every reviewed row into markdown
   ledgers first.
3. Validate all ledgers against the reviewed workbooks.
4. Run one unified Excel write-back only after all P1-P5 ledgers are complete.
5. Build the final 2024 assurance signing date database.

The detailed operating rules are documented in
`P1_P5_LEDGER_FIRST_WORKFLOW.md`.

## Main Programs

- `extract_assurance_dates_2024.py`: main PDF recognition and candidate
  extraction program.
- `apply_all_visual_review_ledgers.py`: unified P1-P5 markdown-ledger validator
  and Excel write-back program.
- `build_2024_assurance_signing_date_database.py`: final database builder with
  ledger/workbook consistency checks.
- `prepare_p1_p2_visual_review.py`, `prepare_p3_visual_review_no_deps.py`,
  `prepare_p5_visual_review_no_deps.py`: visual review preparation tools.
- `render_pdf_pages.py`, `render_p5_candidate_pages.py`, and PowerShell render
  helpers: local page rendering and screenshot utilities.
- `ocr_pdf_page.ps1` and `ocr_image.ps1`: optional Windows OCR helpers for
  scanned/image-only evidence.

## Core Commands

Run a bounded extraction batch:

```powershell
python .\extract_assurance_dates_2024.py --company-limit 30 --output .\assurance_dates_2024_appendix_30.xlsx --progress-every 5
```

Resume an interrupted extraction batch:

```powershell
python .\extract_assurance_dates_2024.py --company-limit 30 --output .\assurance_dates_2024_appendix_30.xlsx --checkpoint .\assurance_dates_2024_appendix_30.checkpoint.jsonl --resume --progress-every 5
```

Validate all staged P1-P5 ledgers without writing Excel:

```powershell
python .\apply_all_visual_review_ledgers.py
```

Write all staged P1-P5 ledgers to reviewed Excel workbooks:

```powershell
python .\apply_all_visual_review_ledgers.py --write
```

Build the final 2024 database:

```powershell
python .\build_2024_assurance_signing_date_database.py
```

## Notes

- Generated Excel, CSV, JSON, checkpoint, image, and production output folders
  are intentionally ignored by Git.
- Individual P1/P2, P3, and P5 write-back scripts are retained only for legacy
  recovery. Normal production use should go through
  `apply_all_visual_review_ledgers.py`.
- The extraction path is appendix-focused. GRI index tables and greenhouse-gas
  statements are treated as traps, not target assurance signing statements.
- Checkpoint files are JSONL and are written after each company, so `--resume`
  can skip completed companies.
