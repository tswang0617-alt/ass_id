# ESG assurance date extraction

This folder contains local tools and working outputs for extracting assurance
report signing dates from 2024 ESG/sustainability PDFs.

## Current state

- Source index: `esggenplus_list_2324_rev.xlsx`
- Main script: `extract_assurance_dates_2024.py`
- Completed sample output: `assurance_dates_2024_sample.xlsx`
- Completed batch output: `assurance_dates_2024_batch_0000.xlsx`
- Batch `0000` covers the first 100 assurance tasks.
- Next run should continue from `--offset 100 --limit 100`.

## Continue command

```powershell
python .\extract_assurance_dates_2024.py --offset 100 --limit 100 --output .\assurance_dates_2024_batch_0100.xlsx --progress-every 20
```

Use segmented runs instead of one full run, because a small number of PDFs may
hang or take much longer than the rest.

## Notes

- The workflow is fully local and does not use external APIs.
- Raw PDF folders are intentionally ignored by Git.
- Chinese numeral dates such as `民國一一四年八月十三日` are supported.
