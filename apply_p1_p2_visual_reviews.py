from __future__ import annotations

from collections import Counter
from pathlib import Path
import sys

import openpyxl


BASE_DIR = Path("production_2024_full_codex_vision") / "p1_p2_visual_review"
QUEUE_PATH = BASE_DIR / "p1_p2_visual_queue.xlsx"
OUTPUT_PATH = BASE_DIR / "p1_p2_visual_reviewed.xlsx"
SUMMARY_PATH = BASE_DIR / "P1_VISUAL_REVIEW_SUMMARY.md"
P2_BATCH1_SUMMARY_PATH = BASE_DIR / "P2_VISUAL_REVIEW_BATCH_001_SUMMARY.md"
P2_BATCH2_SUMMARY_PATH = BASE_DIR / "P2_VISUAL_REVIEW_BATCH_002_SUMMARY.md"
P2_BATCH3_SUMMARY_PATH = BASE_DIR / "P2_VISUAL_REVIEW_BATCH_003_SUMMARY.md"


P1_UPDATES = {
    1: {
        "status": "visual_corrected",
        "date": "2025-08-07",
        "page": 90,
        "note": "PwC accountant limited assurance report page 2; original 2025-12-23 was certificate/ISO validity context, not signing date.",
    },
    2: {
        "status": "visual_confirmed",
        "date": "2025-07-29",
        "page": 91,
        "note": "EY accountant limited assurance report page 3; date visually read as 2025-07-29.",
    },
    3: {
        "status": "visual_confirmed",
        "date": "2025-06-16",
        "page": 213,
        "note": "SGS assurance statement; signature/date area reads Taipei, Taiwan 16 June, 2025.",
    },
    4: {
        "status": "visual_confirmed",
        "date": "2025-04-17",
        "page": 252,
        "note": "BV assurance statement visual confirmation.",
    },
    5: {
        "status": "visual_corrected",
        "date": "2025-07-31",
        "page": 260,
        "note": "Correct PwC accountant assurance signature date; original 2024-03-07 was from non-signing context in a multi-assurance case.",
    },
    6: {
        "status": "visual_corrected",
        "date": "2025-08-11",
        "page": 148,
        "note": "Correct PwC accountant assurance signature date; original 2024-05-14 was an index/reference date.",
    },
    7: {
        "status": "visual_confirmed",
        "date": "2025-05-01",
        "page": 159,
        "note": "BSI independent assurance opinion statement date; excluded the separate GHG opinion statement dated 2025-05-13.",
    },
    8: {
        "status": "visual_corrected",
        "date": "2025-08-08",
        "page": 107,
        "note": "EY accountant limited assurance report page 2; original 2025-04-16 was a weak-context date.",
    },
    9: {
        "status": "visual_confirmed",
        "date": "2025-06-30",
        "page": 175,
        "note": "BSI third-party assurance statement confirmed; company also discloses a KPMG accountant assurance report separately.",
    },
    10: {
        "status": "visual_confirmed",
        "date": "2025-06-30",
        "page": 147,
        "note": "BSI sustainability report assurance statement; excluded adjacent SGS GHG certificate.",
    },
    11: {
        "status": "no_valid_target_statement",
        "date": None,
        "page": None,
        "note": "Only BSI GHG verification and ISO/C-TPAT/management-system pages were visible; original 2025-09-28 is not a target ESG assurance signing date.",
    },
    12: {
        "status": "visual_confirmed",
        "date": "2025-04-11",
        "page": 137,
        "note": "BSI independent third-party assurance opinion statement found at report end; candidate page set had been truncated by index pages.",
    },
    13: {
        "status": "ghg_assurance_only_excluded",
        "date": None,
        "page": None,
        "note": "Visible assurance report is an EY GHG statement assurance report; original 2025-01-06 is an action-table date, not a target signing date.",
    },
    14: {
        "status": "no_explicit_signing_date_on_statement",
        "date": None,
        "page": 134,
        "note": "SGS sustainability assurance statement is visible, but only an assurance work period 2025-03-07 to 2025-04-21 is explicit; no signing/issue date was visible.",
    },
    15: {
        "status": "visual_confirmed",
        "date": "2025-05-26",
        "page": 148,
        "note": "TUV NORD third-party assurance statement; issue date visually read as 2025-05-26.",
    },
    16: {
        "status": "visual_corrected",
        "date": "2025-06-27",
        "page": 96,
        "note": "BSI independent assurance opinion statement date; original 2025-11-27 was an ISO certificate validity date.",
    },
    17: {
        "status": "visual_corrected",
        "date": "2025-07-17",
        "page": 133,
        "note": "PwC accountant limited assurance report page 2; original 2024-06-26 was from an item summary/reference table.",
    },
    18: {
        "status": "visual_confirmed",
        "date": "2025-04-18",
        "page": 88,
        "note": "PwC accountant limited assurance report visual confirmation.",
    },
}


P2_UPDATES = {
    19: {
        "status": "visual_confirmed",
        "date": "2025-07-31",
        "page": 261,
        "note": "BSI third-party independent assurance opinion statement; BSI statement date visually read as 2025-07-31. Company also has a separate Deloitte accountant assurance report, but this row is third-party assurance.",
    },
    20: {
        "status": "visual_confirmed",
        "date": "2025-09-10",
        "page": 39,
        "note": "Baker Tilly/Cheng Feng accountant assurance report; Chinese ROC date visually read as 114-09-10.",
    },
    21: {
        "status": "visual_confirmed",
        "date": "2025-06-27",
        "page": 109,
        "note": "KPMG accountant assurance report; Chinese ROC date visually read as 114-06-27.",
    },
    22: {
        "status": "visual_confirmed",
        "date": "2025-08-13",
        "page": 149,
        "note": "Deloitte accountant assurance report; appendix scan page contains report pages 1-3 and signature date is ROC 114-08-13.",
    },
    23: {
        "status": "visual_confirmed",
        "date": "2025-07-31",
        "page": 124,
        "note": "EY accountant assurance report; Chinese date visually read as 2025-07-31 on the signature page.",
    },
    24: {
        "status": "visual_confirmed",
        "date": "2025-08-14",
        "page": 69,
        "note": "Deloitte accountant assurance report; ROC date visually read as 114-08-14.",
    },
    25: {
        "status": "visual_confirmed",
        "date": "2025-07-31",
        "page": 83,
        "note": "Reanda Taiwan accountant assurance report; Chinese ROC date visually read as 114-07-31.",
    },
    26: {
        "status": "visual_confirmed",
        "date": "2025-08-28",
        "page": 168,
        "note": "EY accountant assurance report appears as a thumbnail overview page; signature/date area was enlarged by local crop for direct visual reading, date 2025-08-28.",
    },
    27: {
        "status": "visual_confirmed",
        "date": "2025-06-23",
        "page": 167,
        "note": "BSI third-party independent assurance opinion statement; statement date visually read as 2025-06-23.",
    },
    28: {
        "status": "visual_confirmed",
        "date": "2025-08-25",
        "page": 164,
        "note": "EY accountant assurance report; ROC date visually read as 114-08-25.",
    },
    29: {
        "status": "visual_confirmed",
        "date": "2025-08-21",
        "page": 48,
        "note": "HLB Candor Taiwan accountant limited assurance report; ROC date visually read as 114-08-21.",
    },
    30: {
        "status": "no_valid_target_statement",
        "date": None,
        "page": None,
        "note": "Contact sheet and PDF term search found only GRI external assurance references and SGS carbon/GHG-related content; no target ESG sustainability assurance statement was visible.",
    },
    31: {
        "status": "no_valid_target_statement",
        "date": None,
        "page": None,
        "note": "Contact sheet and PDF term search did not locate the SGS sustainability assurance statement body; hits were concentrated in GHG inventory/assurance and GRI reference pages, so no ESG assurance signing date was recorded.",
    },
    32: {
        "status": "visual_confirmed",
        "date": "2025-06-24",
        "page": 66,
        "note": "ARES independent assurance opinion statement visible on appendix page; excluded adjacent ISO 14064-1 GHG verification certificate dated 2025-05-29.",
    },
    33: {
        "status": "no_valid_target_statement",
        "date": None,
        "page": None,
        "note": "Contact sheet and PDF term search found GHG assurance information and product/management-system certifications, but no independent ESG sustainability assurance statement.",
    },
    34: {
        "status": "visual_confirmed",
        "date": "2025-08-13",
        "page": 69,
        "note": "Legendary & Steadfast accountant assurance report; ROC date visually read as 114-08-13.",
    },
    35: {
        "status": "visual_confirmed",
        "date": "2025-07-31",
        "page": 75,
        "note": "KPMG accountant limited assurance report shown as a two-page spread; ROC date visually read as 114-07-31.",
    },
    36: {
        "status": "visual_confirmed",
        "date": "2025-07-07",
        "page": 115,
        "note": "BSI third-party independent assurance opinion statement; statement date visually read as 2025-07-07.",
    },
    37: {
        "status": "visual_confirmed",
        "date": "2025-06-03",
        "page": 156,
        "note": "SGS third-party assurance statement signature page; date visually read as 03 June 2025. Excluded adjacent ISO 27001 certificate.",
    },
    38: {
        "status": "visual_confirmed",
        "date": "2025-06-06",
        "page": 139,
        "note": "BSI third-party independent assurance opinion statement; statement date visually read as 2025-06-06.",
    },
    39: {
        "status": "no_valid_target_statement",
        "date": None,
        "page": None,
        "note": "Third-party row was contaminated by a PwC accountant assurance report and ISO/GHG assurance pages; PDF term search did not locate a target third-party ESG sustainability assurance statement, so no signing date was recorded.",
    },
    40: {
        "status": "visual_confirmed",
        "date": "2025-07-31",
        "page": 67,
        "note": "EY accountant assurance report page 2; Chinese date visually read as 2025-07-31.",
    },
    41: {
        "status": "visual_confirmed",
        "date": "2025-06-27",
        "page": 92,
        "note": "TUV Rheinland third-party independent assurance statement; signature area visually read as Taipei, Taiwan 2025-06-27.",
    },
    42: {
        "status": "visual_confirmed",
        "date": "2025-08-11",
        "page": 80,
        "note": "Deloitte accountant assurance report signature page; ROC date visually read as 114-08-11.",
    },
    43: {
        "status": "visual_corrected",
        "date": "2025-06-11",
        "page": 101,
        "note": "Initial candidates hit a later sustainability report correction statement dated 2025-10-15; supplemental PDF search/render located the SGS third-party assurance statement and signature date 2025-06-11.",
    },
    44: {
        "status": "visual_confirmed",
        "date": "2025-07-25",
        "page": 69,
        "note": "AFNOR Asia third-party independent assurance statement; signature block visually read as 2025-07-25.",
    },
    45: {
        "status": "visual_confirmed",
        "date": "2025-04-29",
        "page": 147,
        "note": "BSI Taiwan third-party independent assurance opinion statement; statement date visually read as 2025-04-29.",
    },
    46: {
        "status": "visual_confirmed",
        "date": "2025-08-11",
        "page": 95,
        "note": "Deloitte accountant assurance report two-page spread; ROC date visually read as 114-08-11.",
    },
    47: {
        "status": "low_resolution_manual_review",
        "date": None,
        "page": 99,
        "note": "EY accountant assurance report is embedded as a low-resolution thumbnail on the appendix page; high-zoom render and crop confirmed the target statement but the signing date remains too blurred for reliable visual reading.",
    },
    48: {
        "status": "visual_confirmed",
        "date": "2025-06-18",
        "page": 115,
        "note": "Deloitte accountant assurance report two-page spread; ROC date visually read as 114-06-18.",
    },
}


REVIEW_UPDATES = {**P1_UPDATES, **P2_UPDATES}


def header_map(ws: openpyxl.worksheet.worksheet.Worksheet) -> dict[str, int]:
    return {cell.value: idx for idx, cell in enumerate(ws[1], start=1)}


def write_summary(rows: list[dict[str, object]]) -> None:
    counts = Counter(str(row["status"]) for row in rows)
    lines = [
        "# P1 Visual Review Summary",
        "",
        "- Scope: P1 risky date or review items, sequences 1-18.",
        "- Method: Codex direct visual reading of existing or newly rendered PDF page images; no OCR.",
        "- Source workbook: `p1_p2_visual_queue.xlsx`.",
        "- Output workbook: `p1_p2_visual_reviewed.xlsx`.",
        "",
        "## Status Counts",
        "",
    ]
    for status, count in sorted(counts.items()):
        lines.append(f"- {status}: {count}")
    lines.extend(["", "## Reviewed Items", ""])
    for row in rows:
        date = row["date"] or ""
        page = row["page"] or ""
        lines.append(
            f"- #{row['seq']} {row['code']} {row['name']} {row['atype']}: "
            f"{row['status']}, date={date}, page={page}. {row['note']}"
        )
    SUMMARY_PATH.write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_p2_batch1_summary(rows: list[dict[str, object]]) -> None:
    counts = Counter(str(row["status"]) for row in rows)
    lines = [
        "# P2 Visual Review Batch 001 Summary",
        "",
        "- Scope: P2 visual review sequences 19-28.",
        "- Method: Codex direct visual reading of rendered page images; no OCR.",
        "- Source workbook: `p1_p2_visual_queue.xlsx`.",
        "- Output workbook: `p1_p2_visual_reviewed.xlsx`.",
        "- Handling: updates are appended to existing P1 review logic and do not overwrite the source queue.",
        "",
        "## Status Counts",
        "",
    ]
    for status, count in sorted(counts.items()):
        lines.append(f"- {status}: {count}")
    lines.extend(["", "## Reviewed Items", ""])
    for row in rows:
        date = row["date"] or ""
        page = row["page"] or ""
        lines.append(
            f"- #{row['seq']} {row['code']} {row['name']} {row['atype']}: "
            f"{row['status']}, date={date}, page={page}. {row['note']}"
        )
    P2_BATCH1_SUMMARY_PATH.write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_p2_batch2_summary(rows: list[dict[str, object]]) -> None:
    counts = Counter(str(row["status"]) for row in rows)
    lines = [
        "# P2 Visual Review Batch 002 Summary",
        "",
        "- Scope: P2 visual review sequences 29-38.",
        "- Method: Codex direct visual reading of rendered page images, plus read-only PDF term search for missing target statements; no OCR.",
        "- Source workbook: `p1_p2_visual_queue.xlsx`.",
        "- Output workbook: `p1_p2_visual_reviewed.xlsx`.",
        "- Handling: updates are appended to existing review logic and do not overwrite the source queue.",
        "",
        "## Status Counts",
        "",
    ]
    for status, count in sorted(counts.items()):
        lines.append(f"- {status}: {count}")
    lines.extend(["", "## Reviewed Items", ""])
    for row in rows:
        date = row["date"] or ""
        page = row["page"] or ""
        lines.append(
            f"- #{row['seq']} {row['code']} {row['name']} {row['atype']}: "
            f"{row['status']}, date={date}, page={page}. {row['note']}"
        )
    P2_BATCH2_SUMMARY_PATH.write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_p2_batch3_summary(rows: list[dict[str, object]]) -> None:
    counts = Counter(str(row["status"]) for row in rows)
    lines = [
        "# P2 Visual Review Batch 003 Summary",
        "",
        "- Scope: P2 visual review sequences 39-48.",
        "- Method: Codex direct visual reading of rendered page images, plus read-only PDF term search/render for missing or contaminated target statements; no OCR.",
        "- Source workbook: `p1_p2_visual_queue.xlsx`.",
        "- Output workbook: `p1_p2_visual_reviewed.xlsx`.",
        "- Handling: updates are appended to existing review logic and do not overwrite the source queue.",
        "",
        "## Status Counts",
        "",
    ]
    for status, count in sorted(counts.items()):
        lines.append(f"- {status}: {count}")
    lines.extend(["", "## Reviewed Items", ""])
    for row in rows:
        date = row["date"] or ""
        page = row["page"] or ""
        lines.append(
            f"- #{row['seq']} {row['code']} {row['name']} {row['atype']}: "
            f"{row['status']}, date={date}, page={page}. {row['note']}"
        )
    P2_BATCH3_SUMMARY_PATH.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> None:
    wb = openpyxl.load_workbook(QUEUE_PATH)
    ws = wb["P1_P2視覺工作隊列"]
    headers = header_map(ws)

    required = [
        "視覺工作序號",
        "codex_review_status",
        "codex_reviewed_date",
        "codex_reviewed_page",
        "codex_review_note",
        "公司代碼",
        "公司簡稱",
        "確信類型",
    ]
    missing = [name for name in required if name not in headers]
    if missing:
        raise RuntimeError(f"Missing columns: {missing}")

    reviewed_rows: list[dict[str, object]] = []
    for row_idx in range(2, ws.max_row + 1):
        seq = ws.cell(row_idx, headers["視覺工作序號"]).value
        if seq not in REVIEW_UPDATES:
            continue
        update = REVIEW_UPDATES[seq]
        ws.cell(row_idx, headers["codex_review_status"]).value = update["status"]
        ws.cell(row_idx, headers["codex_reviewed_date"]).value = update["date"]
        ws.cell(row_idx, headers["codex_reviewed_page"]).value = update["page"]
        ws.cell(row_idx, headers["codex_review_note"]).value = update["note"]
        reviewed_rows.append(
            {
                "seq": seq,
                "code": ws.cell(row_idx, headers["公司代碼"]).value,
                "name": ws.cell(row_idx, headers["公司簡稱"]).value,
                "atype": ws.cell(row_idx, headers["確信類型"]).value,
                **update,
            }
        )

    if len(reviewed_rows) != len(REVIEW_UPDATES):
        raise RuntimeError(f"Expected {len(REVIEW_UPDATES)} updates, wrote {len(reviewed_rows)}")

    summary = wb["摘要"] if "摘要" in wb.sheetnames else wb.create_sheet("摘要")
    summary["A10"] = "P1 Codex visual reviewed"
    summary["B10"] = len(reviewed_rows)
    summary["A11"] = "P1 no OCR"
    summary["B11"] = "yes"
    summary["A12"] = "P1 reviewed workbook"
    summary["B12"] = OUTPUT_PATH.name
    summary["A13"] = "P2 batch 001 Codex visual reviewed"
    summary["B13"] = len(P2_UPDATES)
    summary["A14"] = "P2 batch 001 no OCR"
    summary["B14"] = "yes"
    summary["A15"] = "P2 batch 002 Codex visual reviewed"
    summary["B15"] = 10
    summary["A16"] = "P2 batch 002 no OCR"
    summary["B16"] = "yes"
    summary["A17"] = "P2 batch 003 Codex visual reviewed"
    summary["B17"] = 10
    summary["A18"] = "P2 batch 003 no OCR"
    summary["B18"] = "yes"

    wb.save(OUTPUT_PATH)
    write_summary([row for row in reviewed_rows if row["seq"] in P1_UPDATES])
    write_p2_batch1_summary([row for row in reviewed_rows if 19 <= row["seq"] <= 28])
    write_p2_batch2_summary([row for row in reviewed_rows if 29 <= row["seq"] <= 38])
    write_p2_batch3_summary([row for row in reviewed_rows if 39 <= row["seq"] <= 48])
    print(f"Wrote {OUTPUT_PATH}")
    print(f"Wrote {SUMMARY_PATH}")
    print(f"Wrote {P2_BATCH1_SUMMARY_PATH}")
    print(f"Wrote {P2_BATCH2_SUMMARY_PATH}")
    print(f"Wrote {P2_BATCH3_SUMMARY_PATH}")


if __name__ == "__main__":
    if "--allow-individual-writeback" not in sys.argv:
        raise SystemExit(
            "Individual P1/P2 Excel writeback is disabled by the current ledger-first workflow. "
            "Stage results in markdown ledgers, then run `python .\\apply_all_visual_review_ledgers.py --write` "
            "after P1-P5 are complete. Use --allow-individual-writeback only for explicit legacy recovery."
        )
    sys.argv.remove("--allow-individual-writeback")
    main()
