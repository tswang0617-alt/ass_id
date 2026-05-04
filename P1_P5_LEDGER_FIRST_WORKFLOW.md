# P1-P5 Ledger-First Workflow

Last updated: 2026-05-04

## Core Rule

P1-P5 visual-review results must be staged in markdown ledgers first.

Do not write reviewed Excel workbooks after individual P1/P2/P3/P5 batches. After all P1-P5 rows are complete, perform one unified formal Excel write-back from the staged markdown ledgers.

## Scope

- P1: `P1_risky_date_or_review`
- P2: `P2_no_date_visual_needed`
- P3: `P3_no_date_low_confidence`
- P4: auto high-confidence records not selected into the formal visual-review queue
- P5: `P5_medium_spot_check`
- P0: timeout/system-engineering exclusions, not part of usable signing-date records

## Ledger Files

- P1/P2 ledger: `P1_P2_EXCEL_WRITEBACK_LEDGER_2026-05-04.md`
- P3 ledger: `P3_EXCEL_WRITEBACK_LEDGER_2026-05-04.md`
- P5 ledger: `P5_EXCEL_WRITEBACK_LEDGER_2026-05-04.md`

Each ledger row should record:

- `seq`
- `ticker`
- `company`
- `status`
- `date`
- `page`
- `note`

Use `staged_not_written` until the unified Excel write-back is completed.

## Visual Evidence Rule

Signing dates must come from direct visual reading of rendered images, contact sheets, screenshots, enlarged images, or crops.

PDF text layer may be used only to locate candidate pages. It must not be used as the final source of signing dates.

## Authorization Rule

Routine visual work is authorized and should be performed directly:

- render pages
- create contact sheets
- crop or enlarge signature/date areas
- inspect screenshots
- stage markdown ledger records

If platform or sandbox permissions block filesystem/system access, record the blocked path/action and continue using a writable project location when safe. Formal Excel write-back is still authorized, but if the platform blocks it, replay from ledger through the approved system-level path.

## Status Rules

- `visual_confirmed`: visible date matches or directly confirms the extraction.
- `visual_corrected`: visible signing date differs from the extracted date and replaces it.
- `no_valid_target_statement`: no target ESG/sustainability assurance statement is found.
- `ghg_assurance_only_excluded`: only GHG/ISO 14064 assurance is visible, not the target sustainability assurance statement.
- `no_explicit_signing_date_on_statement`: target statement exists, but no explicit signing or issue date is visible.
- `low_resolution_manual_review`: target statement exists, but the date is too blurred to read reliably.
- `visual_render_blocked_manual_review`: rendering tools could not produce usable visual evidence.

Only `visual_confirmed`, `visual_corrected`, and P4 `auto_high_confidence` records flow into the usable signing-date database.

## Unified Excel Write-Back

Dry-run validation:

```powershell
python .\apply_all_visual_review_ledgers.py
```

Formal write-back after all P1-P5 ledgers are complete:

```powershell
python .\apply_all_visual_review_ledgers.py --write
```

Expected dry-run behavior:

- Parse all staged ledgers.
- Validate expected sequence coverage.
- Compare ledgers against current reviewed workbooks.
- Write no Excel files.

Current validated staged counts:

- P1/P2: `212`
- P3: `450`
- P5: `10`
- Total staged ledger rows: `672`

## Legacy Script Guard

The old individual write-back scripts are no longer the normal workflow:

- `apply_p1_p2_visual_reviews.py`
- `apply_p3_visual_reviews.py`
- `apply_p5_visual_reviews.py`

They now stop by default and point to `apply_all_visual_review_ledgers.py --write`.

Use `--allow-individual-writeback` only for explicit legacy recovery.

## Database Build Rule

The 2024 signing-date database must be built only after reviewed workbooks match the staged P1-P5 markdown ledgers.

Database builder:

```powershell
python .\build_2024_assurance_signing_date_database.py
```

The builder now preflights ledger/workbook consistency before generating:

- `production_2024_full_codex_vision\assurance_signing_date_database\assurance_signing_dates_2024_database.xlsx`
- `production_2024_full_codex_vision\assurance_signing_date_database\assurance_signing_dates_2024_database.csv`
- `production_2024_full_codex_vision\assurance_signing_date_database\assurance_signing_dates_2024_usable.csv`

Current 2024 database counts:

- All assurance-service rows: `861`
- Usable signing-date rows: `794`
- Manual-review-needed rows: `24`
- Excluded rows: `42`
- System-timeout rows: `1`

## Working Pattern For Future Years

1. Run full-year extraction and create the formal review queue.
2. Prepare visual-review queues/contact sheets for P1, P2, P3, and P5.
3. For every reviewed batch, write markdown ledger rows only.
4. Record platform render/crop/write blocks in workflow notes.
5. After all P1-P5 rows are staged, run unified dry-run validation.
6. Run one unified Excel write-back with `--write`.
7. Read back and verify mismatches are `0`.
8. Build the final signing-date database.
