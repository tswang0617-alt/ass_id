# Codex Permission And Batch Workflow Notes

Date: 2026-05-02

## Background

During the 2024 assurance-date production workflow, we clarified an important operating issue: once the extraction and visual-review logic is agreed, rendering, cropping, reading, and workbook writing should be handled by Codex in batches instead of asking the user to confirm every single row.

The user should only need to confirm the overall scope, rules, and exception policy. Per-row confirmation slows the workflow and defeats the purpose of automation.

## Two Permission Tracks

### 1. System Read / Write Permission

These confirmations come from the sandbox / approval layer when Codex needs system-level access to inspect or write protected locations in the workspace. This track is for system-gated actions such as listing folders, opening known project files, reading logs, checking workbook structure, inspecting existing review images, or writing to a folder that the platform blocks even though the project work itself is approved.

This is a tool-environment restriction, not a project-logic requirement.

Useful adjustment:

- Approve stable command prefixes for safe, repeated operations.
- Prefer fixed project scripts over many one-off commands.
- Keep broad or destructive permissions unapproved unless explicitly needed.

Examples of project-specific read prefixes:

- Read project summary files with `Get-Content`.
- List known project folders with `Get-ChildItem`.
- Inspect existing workbook or image metadata with a named read-only helper script.
- Open the known production folder with `Start-Process explorer.exe` when the user wants a folder view.

Examples that should remain restricted:

- Arbitrary `python -c` commands.
- Broad shell access with unrestricted scripting.
- Destructive commands such as delete, reset, overwrite, or mass move operations.
- Any command that writes outside the agreed project workspace.

### 2. Work Rendering And Visual-Processing Permission

These confirmations are project-work permissions. They cover actions that create or update workflow artifacts while reviewing the PDFs, including rendering pages, taking screenshots, producing supplemental crops, enlarging low-resolution regions, and writing reviewed results or batch summaries to the agreed output folder.

The preferred model is:

- Confirm the batch scope once.
- Confirm the review policy once.
- Treat routine rendering, screenshots, supplemental crops, enlarged images, and staged write-back records as authorized working actions inside the approved batch.
- Let Codex process rows automatically inside the approved scope.
- Stop only for policy exceptions, unclear data, unexpected file structure, risky writes, or work outside the approved batch.

This track is separate from system read permission. Approving read access does not automatically approve new rendering/cropping work, and approving a work batch does not imply broad filesystem permission outside the project workspace.

## Operating Rule For Permission Handling

When a future step needs additional system-level read permission from the sandbox or approval layer, Codex should mark that need clearly before proceeding so the user can distinguish it from normal project work.

When the step is part of the approved visual-review workflow, such as rendering pages, screenshots, supplemental crops, enlarged images, workbook updates, or batch summaries inside the approved scope, Codex should handle it directly without asking for per-row confirmation.

Routine crop confirmation is therefore not a separate approval checkpoint. Codex should create the needed crop/enlarged working image directly, preferably in an already writable project working folder, and continue the visual review.

If an approved visual-review step is blocked by platform-level filesystem permission, Codex should not immediately trigger an escalation popup. Codex should first label it as `System Permission Needed`, explain the exact blocked path/action, and use an already writable project location for temporary artifacts when that is safe. Formal write-back to the protected production folder should wait until the user explicitly allows that system write permission.

### Blocked Formal Excel Write-Back Rule

When formal Excel write-back is blocked by platform-level filesystem permission, Codex must first create or update a markdown write-back ledger before requesting or using system escalation.

The ledger must include:

- Target workbook path.
- Target sheet and columns.
- Exact row identifiers.
- Exact values to write.
- Backup file name or backup policy.
- Whether the write-back is `pending_system_permission`, `completed`, or `failed`.
- Read-back verification result after the write succeeds.

After the ledger exists, any later system-authorized write must be performed from the ledger content, not reconstructed from memory or a chat summary.

Current active ledger example:

- `P2_EXCEL_WRITEBACK_LEDGER_2026-05-03.md`

### Preferred Batch Staging Model

For the P1-P5 visual-review workflow, the safer default is:

- After each reviewed batch, write the exact results to a markdown ledger first.
- Mark those rows as `staged_not_written` until all P1-P5 rows are complete.
- Do not perform formal Excel write-back after individual P1/P2/P3/P5 batches.
- After the full P1-P5 extraction scope is reviewed, perform one unified formal Excel write-back from the accumulated ledger records.
- After the unified write-back, read all reviewed Excel workbooks back and mark the staged ledgers as `completed`.

This reduces authorization prompts, keeps a durable audit trail, and ensures all later Excel writes are replayed from recorded batch data rather than reconstructed from memory.

Formal write-back entrypoint:

```powershell
python .\apply_all_visual_review_ledgers.py --write
```

Without `--write`, the script runs a dry validation only and writes no Excel files.

## Agreed Automation Direction

For future visual-review work, Codex should be allowed to automatically perform the following once the scope is agreed:

- Render review pages.
- Create supplemental crops or enlarged images.
- Read visible signing dates directly from rendered images.
- Write reviewed status, date, page, and note back to the agreed workbook.
- Produce a short batch summary after completion.

The user should not need to approve each row individually.

## Review Status Rules

Use these result categories consistently:

- `visual_confirmed`: visible date matches the extraction or is directly confirmed.
- `visual_corrected`: visible signing date differs from the extracted date and is corrected.
- `no_valid_target_statement`: no target ESG assurance statement is found.
- `ghg_assurance_only_excluded`: only GHG assurance is visible, not the target sustainability assurance statement.
- `no_explicit_signing_date_on_statement`: target statement exists, but no explicit signing or issue date is visible.
- `low_resolution_manual_review`: target statement is visible, but the date is too blurred to read reliably.
- `visual_render_blocked_manual_review`: platform/rendering tools could not produce usable visual evidence, so the original extraction must not be treated as visually confirmed.

## Safety Boundaries

For this project, keep these boundaries:

- Original PDF files are read-only.
- Outputs stay inside the agreed project workspace.
- For `production_2024_full_codex_vision`, do not process beyond the user-approved batch scope.
- Do not execute third-batch-after content unless the user explicitly resumes that work.
- Do not overwrite reviewed workbook results without a clear batch plan.
- Do not guess dates from weak text-layer context when the visual evidence is unclear.

## Practical Recommendation For Tomorrow

To reduce permission prompts while keeping control:

1. Package repeated work into named Python scripts.
2. Approve only those script prefixes when prompted.
3. Let Codex process the approved batch automatically.
4. Review the final summary and exception list, not every row.

The ideal workflow is:

```powershell
python .\prepare_p1_p2_visual_review.py
python .\apply_p1_p2_visual_reviews.py
```

For new batches, create similarly named scripts or add explicit batch arguments so the permission approval remains narrow and understandable.

## Current Pause State

As of this note, the user asked to pause:

- Opened `production_2024_full_codex_vision`.
- Do not take further action.
- Do not execute content after the third batch.

Tomorrow's work should start by confirming the next allowed batch scope before running any additional processing.

## Permission Event Log

### 2026-05-04 P2 Final Excel Writeback

- Sandbox write attempt was blocked while creating the final Excel backup for `p1_p2_visual_reviewed.xlsx`.
- No staged P2 data was lost; the writeback payload was already recorded in `P2_EXCEL_WRITEBACK_LEDGER_2026-05-03.md`.
- The Excel writeback was rerun with explicit system-level authorization, using the ledger as the source of truth.
- Read-back verification completed with `mismatches=0` for P2 rows `79-212`.

### 2026-05-04 P3 Visual Review Setup

- Sandbox write attempt was blocked while creating `production_2024_full_codex_vision\p3_visual_review`.
- The P3 queue preparation was rerun with explicit system-level authorization and completed successfully.
- Generated P3 queue artifacts: `p3_visual_queue.csv`, `p3_visual_queue.xlsx`, and the `contact_sheets` output folder.

### 2026-05-04 P3 Contact Sheet Rendering

- The first sandbox rendering attempt for P3 contact sheets failed while saving JPG outputs.
- The rendering workflow was rerun with explicit system-level authorization.
- The authorized rendering process completed all `450` P3 contact sheets.

### 2026-05-04 P3 Reviewed Workbook Copy

- Sandbox copy attempt was blocked while creating `p3_visual_reviewed.xlsx`.
- The reviewed workbook copy was rerun with explicit system-level authorization.
- Target workbook created: `production_2024_full_codex_vision\p3_visual_review\p3_visual_reviewed.xlsx`.

### 2026-05-04 P3 Supplemental Crop Rendering

- Sandbox write attempt was blocked while creating `production_2024_full_codex_vision\p3_visual_review\debug_crops`.
- The supplemental crop was rerun with explicit system-level authorization.
- Crop output was used only as visual evidence to read an embedded accountant-report signature date for P3 row `16`.

### 2026-05-04 P3 Crop Authorization Rule

- User confirmed that crop-based visual confirmation is part of the routine authorization mechanism and should not require a separate manual question.
- For P3, contact sheet rendering, single-page visual checks, supplemental crops, and staged ledger entries are treated as authorized working actions.
- If the platform/sandbox blocks a crop or render command, record the block here and rerun through the authorized path when needed.

### 2026-05-04 P3 Row 31 Supplemental Crop Rendering

- Sandbox/GDI+ save was blocked while creating supplemental crops from `production_2024_full_codex_vision\batch_0005_1338-1464_review_images\1460_宏遠_第三方確信_p0144.png`.
- The crop command was rerun with explicit authorization under the routine P3 crop workflow.
- Crop outputs `crop_0031_1460_p0144_afaq_date.png` and `crop_0031_1460_p0144_afaq_date2.png` were used only as visual evidence.
- Result: the AFAQ/AFNOR AA1000 assurance statement was visible, but the date line remained unreadable; P3 row `31` was staged as `low_resolution_manual_review`.

### 2026-05-04 P3 Row 43 Supplemental Crop Procedure Change

- Saving supplemental crops under `production_2024_full_codex_vision\p3_visual_review\debug_crops` was blocked by the platform/ACL.
- Per user instruction, routine crop confirmation must not trigger another approval prompt.
- Procedure changed to save routine supplemental crops in workspace-root `p3_visual_review_working_crops`, which is writable without escalation.
- Crop `crop_0043_1608_p0104_kpmg_date2.png` was used only as visual evidence to read P3 row `43`; no Excel data was written from this crop step.

### 2026-05-04 P3 Row 63 Optional High-Resolution Render Block

- Routine crops were saved successfully in workspace-root `p3_visual_review_working_crops`.
- An optional browser-based high-resolution render attempt for P3 row `63` was blocked by the platform with a Chrome Crashpad access-denied error.
- No manual approval was requested for this optional render because routine crop review had already been authorized and the row could be staged safely as `low_resolution_manual_review`.
- Result: P3 row `63` was recorded in `P3_EXCEL_WRITEBACK_LEDGER_2026-05-04.md` with blank date, page `104`, and a low-resolution manual-review note.

### 2026-05-04 P3 Routine Crop Confirmation Reaffirmed

- User reaffirmed that routine crop confirmation should be performed directly by Codex.
- Procedure: for P3, use `p3_visual_review_working_crops` for supplemental crops, enlarged images, and single-page rerenders when needed; do not ask the user before creating these routine visual evidence files.
- Only record or escalate when the platform blocks filesystem/system access, or when the action would leave the approved visual-review scope.

### 2026-05-04 P3 Routine Crop Confirmation Procedure Update

- User clarified again that routine crop confirmation should be executed directly, and the procedure may be adjusted when needed to keep the review moving.
- Operational rule: if a P3 row needs ordinary crop/enlargement/rerender confirmation to read an assurance statement, signature block, page, or date, Codex should perform it immediately without asking for approval.
- This does not change the system-read authorization boundary: system/platform access blocks are still recorded and escalated only when needed.

### 2026-05-04 P3 Excel Writeback Completion

- P3 visual extraction completed for all `450` queued rows and was staged in `P3_EXCEL_WRITEBACK_LEDGER_2026-05-04.md`.
- The first sandbox writeback attempt was blocked while creating the Excel backup, before any workbook data was changed.
- The writeback was rerun with explicit system-level authorization using `apply_p3_visual_reviews.py`.
- Backup created: `production_2024_full_codex_vision\p3_visual_review\p3_visual_reviewed.before_p3_writeback_20260504_193634.xlsx`.
- Target workbook updated: `production_2024_full_codex_vision\p3_visual_review\p3_visual_reviewed.xlsx`.
- Read-back verification completed with `450` rows written, `450` rows read back, and `0` mismatches.

### 2026-05-04 P5 Render/Crop Authorization Handling

- User confirmed that routine rendering and cropping were already authorized and should not trigger per-step approval questions.
- Procedure used for P5: save routine contact sheets, supplemental renders, and temporary crops under workspace-root `p5_visual_review_working_contact_sheets` when `production_2024_full_codex_vision` output folders are blocked by the platform.
- P5 row `5` (`3088`) was blocked by the render platform itself: WinRT failed for p0131-p0138 with HRESULT `0x80048040`, Chrome headless fallback produced blank screenshots, and no usable existing PNG/JPG was available.
- Because no visual evidence was available for row `5`, it was recorded as `visual_render_blocked_manual_review` with blank reviewed date/page instead of carrying forward an unverified extracted date.

### 2026-05-04 P5 Excel Writeback Completion

- P5 visual extraction completed for all `10` queued spot-check rows and was staged in `P5_EXCEL_WRITEBACK_LEDGER_2026-05-04.md`.
- The first sandbox writeback attempt was blocked while creating the Excel backup, before any workbook data was changed.
- The writeback was rerun with explicit system-level authorization using `apply_p5_visual_reviews.py`.
- Backup created: `production_2024_full_codex_vision\p5_visual_review\p5_visual_reviewed.before_p5_writeback_20260504_212222.xlsx`.
- Target workbook updated: `production_2024_full_codex_vision\p5_visual_review\p5_visual_reviewed.xlsx`.
- Read-back verification completed with `10` rows written, `10` rows read back, and `0` mismatches.
- Status counts: `visual_corrected=8`, `visual_confirmed=1`, `visual_render_blocked_manual_review=1`.

### 2026-05-04 P1-P5 2024 Signing-Date Database Completion

- P1/P2, P3, P5 reviewed workbooks were integrated with the full 2024 extraction workbook.
- P4 was defined operationally as the full-workbook rows that were not selected into the formal visual-review queue and retained `high` extraction status.
- The first attempt to create `production_2024_full_codex_vision\assurance_signing_date_database` was blocked by the platform/ACL.
- The database build was rerun with explicit system-level authorization using `build_2024_assurance_signing_date_database.py`.
- Output workbook: `production_2024_full_codex_vision\assurance_signing_date_database\assurance_signing_dates_2024_database.xlsx`.
- Output CSVs: `assurance_signing_dates_2024_database.csv` and `assurance_signing_dates_2024_usable.csv`.
- Validation completed with `861` all records, `794` usable signing-date records, `24` manual-review-needed records, `42` excluded records, and `1` system-timeout record.

### 2026-05-04 P1-P5 Unified Ledger-First Program Update

- User adjusted the formal workflow: P1-P5 must all be written to markdown ledgers first, and Excel should be written only once after all P1-P5 visual review rows are complete.
- Added unified write-back entrypoint: `apply_all_visual_review_ledgers.py`.
- Unified dry-run validation completed with `672` staged ledger rows: `P1/P2=212`, `P3=450`, `P5=10`, and `0` existing workbook mismatches.
- Added `P1_P2_EXCEL_WRITEBACK_LEDGER_2026-05-04.md` to bring historical P1/P2 results into the ledger-first model.
- Legacy individual write-back scripts now require `--allow-individual-writeback`; by default they stop and direct the workflow to `apply_all_visual_review_ledgers.py --write`.
- Database builder now validates that reviewed workbooks match all staged P1-P5 ledgers before generating the 2024 signing-date database.
- Dedicated workflow knowledge base created: `P1_P5_LEDGER_FIRST_WORKFLOW.md`.
