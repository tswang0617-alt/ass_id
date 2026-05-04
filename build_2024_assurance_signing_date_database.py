from __future__ import annotations

from collections import Counter
from pathlib import Path
import csv
import html
import zipfile
import xml.etree.ElementTree as ET

from apply_all_visual_review_ledgers import LEDGER_SPECS, parse_ledger, read_back


BASE = Path("production_2024_full_codex_vision")
FULL_XLSX = BASE / "assurance_dates_2024_full_codex_vision.xlsx"
FORMAL_QUEUE_XLSX = BASE / "formal_result_review_queue.xlsx"
P1_P2_REVIEWED_XLSX = BASE / "p1_p2_visual_review" / "p1_p2_visual_reviewed.xlsx"
P3_REVIEWED_XLSX = BASE / "p3_visual_review" / "p3_visual_reviewed.xlsx"
P5_REVIEWED_XLSX = BASE / "p5_visual_review" / "p5_visual_reviewed.xlsx"

OUTPUT_DIR = BASE / "assurance_signing_date_database"
OUTPUT_ALL_CSV = OUTPUT_DIR / "assurance_signing_dates_2024_database.csv"
OUTPUT_USABLE_CSV = OUTPUT_DIR / "assurance_signing_dates_2024_usable.csv"
OUTPUT_XLSX = OUTPUT_DIR / "assurance_signing_dates_2024_database.xlsx"
OUTPUT_SUMMARY = OUTPUT_DIR / "ASSURANCE_SIGNING_DATES_2024_DATABASE_SUMMARY.md"

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def q(tag: str) -> str:
    return f"{{{NS_MAIN}}}{tag}"


def col_index(col: str) -> int:
    value = 0
    for char in col:
        value = value * 26 + ord(char.upper()) - ord("A") + 1
    return value


def cell_ref(row: int, col: int) -> str:
    letters = ""
    while col:
        col, remainder = divmod(col - 1, 26)
        letters = chr(ord("A") + remainder) + letters
    return f"{letters}{row}"


def read_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    return ["".join(t.text or "" for t in si.iter(q("t"))) for si in root.findall(q("si"))]


def read_cell(cell: ET.Element, shared_strings: list[str]) -> str:
    cell_type = cell.get("t")
    if cell_type == "inlineStr":
        return "".join(t.text or "" for t in cell.iter(q("t")))
    value = cell.find(q("v"))
    text = "" if value is None or value.text is None else value.text
    if cell_type == "s" and text:
        return shared_strings[int(text)]
    return text


def read_xlsx_sheet(path: Path, sheet_xml: str = "xl/worksheets/sheet1.xml") -> list[dict[str, str]]:
    with zipfile.ZipFile(path, "r") as zf:
        shared_strings = read_shared_strings(zf)
        root = ET.fromstring(zf.read(sheet_xml))

    sheet_data = root.find(q("sheetData"))
    if sheet_data is None:
        return []
    rows = sheet_data.findall(q("row"))
    if not rows:
        return []

    headers_by_col: dict[int, str] = {}
    for cell in rows[0].findall(q("c")):
        ref = cell.get("r", "")
        col = "".join(ch for ch in ref if ch.isalpha())
        headers_by_col[col_index(col)] = read_cell(cell, shared_strings)

    ordered_cols = sorted(headers_by_col)
    output: list[dict[str, str]] = []
    for row in rows[1:]:
        values_by_col: dict[int, str] = {}
        for cell in row.findall(q("c")):
            ref = cell.get("r", "")
            col = "".join(ch for ch in ref if ch.isalpha())
            values_by_col[col_index(col)] = read_cell(cell, shared_strings)
        output.append({headers_by_col[col]: values_by_col.get(col, "") for col in ordered_cols})
    return output


def record_key(row: dict[str, str]) -> tuple[str, str, str, str, str, str]:
    return (
        row.get("公司代碼", "").strip(),
        row.get("公司簡稱", "").strip(),
        row.get("確信類型", "").strip(),
        row.get("有效確信類型", "").strip(),
        row.get("Excel登錄機構", "").strip(),
        row.get("PDF檔名", "").strip(),
    )


def review_key(row: dict[str, str]) -> tuple[str, str, str, str, str, str]:
    return record_key(row)


def final_status(priority: str, review_status: str, original_status: str, final_date: str) -> tuple[str, str]:
    if priority == "P0_timeout_excluded":
        return "system_timeout", "system_timeout_excluded"
    if review_status in {"visual_confirmed", "visual_corrected"} and final_date:
        return "usable", "visual_reviewed"
    if review_status == "no_valid_target_statement":
        return "excluded", "excluded_no_valid_target_statement"
    if review_status == "ghg_assurance_only_excluded":
        return "excluded", "excluded_ghg_assurance_only"
    if review_status in {
        "low_resolution_manual_review",
        "no_explicit_signing_date_on_statement",
        "visual_render_blocked_manual_review",
    }:
        return "manual_review_needed", review_status
    if priority == "P4_auto_high_confidence" and original_status == "high" and final_date:
        return "usable", "auto_high_confidence"
    if final_date:
        return "usable", "unreviewed_original_date"
    return "manual_review_needed", "missing_final_signing_date"


def merge_records() -> list[dict[str, str]]:
    full_rows = read_xlsx_sheet(FULL_XLSX, "xl/worksheets/sheet1.xml")
    formal_rows = read_xlsx_sheet(FORMAL_QUEUE_XLSX, "xl/worksheets/sheet2.xml")
    reviewed_rows = (
        [(row, "P1_P2") for row in read_xlsx_sheet(P1_P2_REVIEWED_XLSX)]
        + [(row, "P3") for row in read_xlsx_sheet(P3_REVIEWED_XLSX)]
        + [(row, "P5") for row in read_xlsx_sheet(P5_REVIEWED_XLSX)]
    )

    priority_by_key = {record_key(row): row for row in formal_rows}
    review_by_key: dict[tuple[str, str, str, str, str, str], tuple[dict[str, str], str]] = {}
    for row, source in reviewed_rows:
        key = review_key(row)
        if key in review_by_key:
            raise RuntimeError(f"Duplicate reviewed key: {key}")
        review_by_key[key] = (row, source)

    merged: list[dict[str, str]] = []
    for index, row in enumerate(full_rows, 1):
        key = record_key(row)
        priority_row = priority_by_key.get(key)
        review_tuple = review_by_key.get(key)
        review_row = review_tuple[0] if review_tuple else {}
        review_source = review_tuple[1] if review_tuple else ""

        priority = priority_row.get("補判優先分類", "") if priority_row else "P4_auto_high_confidence"
        original_status = row.get("狀態", "")
        original_date = row.get("簽署日期", "")
        original_page = row.get("日期頁碼", "")
        review_status = review_row.get("codex_review_status", "")
        reviewed_date = review_row.get("codex_reviewed_date", "")
        reviewed_page = review_row.get("codex_reviewed_page", "")
        review_note = review_row.get("codex_review_note", "")

        if review_status in {"visual_confirmed", "visual_corrected"}:
            final_date = reviewed_date
            final_page = reviewed_page
            final_source = "visual_review"
        elif priority == "P4_auto_high_confidence":
            final_date = original_date
            final_page = original_page
            final_source = "auto_high_confidence"
        else:
            final_date = ""
            final_page = reviewed_page if reviewed_page else ""
            final_source = "not_usable_without_manual_review"

        quality_bucket, quality_status = final_status(priority, review_status, original_status, final_date)

        merged.append(
            {
                "database_row_id": str(index),
                "report_year": row.get("報告年度", ""),
                "market": row.get("市場別", ""),
                "ticker": row.get("公司代碼", ""),
                "company_name": row.get("公司名稱", ""),
                "company_short_name": row.get("公司簡稱", ""),
                "assurance_type": row.get("確信類型", ""),
                "effective_assurance_type": row.get("有效確信類型", ""),
                "assurance_provider": row.get("Excel登錄機構", ""),
                "assurance_standard": row.get("Excel登錄準則", ""),
                "accountant_opinion_type": row.get("會計師意見類型", ""),
                "pdf_filename": row.get("PDF檔名", ""),
                "priority_group": priority,
                "review_source": review_source,
                "codex_review_status": review_status,
                "final_quality_bucket": quality_bucket,
                "final_quality_status": quality_status,
                "final_signing_date": final_date,
                "final_signing_page": final_page,
                "final_date_source": final_source,
                "original_extraction_status": original_status,
                "original_signing_date": original_date,
                "original_date_text": row.get("原始日期文字", ""),
                "original_assurance_page": row.get("確信頁碼", ""),
                "original_date_page": original_page,
                "extraction_method": row.get("抽取方式", ""),
                "confidence_score": row.get("信心分數", ""),
                "date_score": row.get("日期分數", ""),
                "problem_codes": row.get("PDF重新搜尋問題代碼", ""),
                "review_reason": row.get("需複核原因", ""),
                "analysis_sample": row.get("分析樣本", ""),
                "exclusion_reason": row.get("排除分析原因", ""),
                "visual_review_note": review_note,
            }
        )

    full_keys = {record_key(row) for row in full_rows}
    orphan_reviews = sorted(set(review_by_key) - full_keys)
    if orphan_reviews:
        raise RuntimeError(f"Reviewed rows not found in full workbook: {orphan_reviews[:5]}")
    return merged


def validate_reviewed_workbooks_match_ledgers() -> None:
    """Prevent database builds from using stale reviewed Excel workbooks."""
    problems: list[str] = []
    for spec in LEDGER_SPECS:
        updates = parse_ledger(spec)
        found, _counts = read_back(spec.workbook_path)
        mismatches = [seq for seq in updates if found.get(seq) != updates[seq]]
        missing = sorted(set(updates) - set(found))
        if mismatches or missing:
            problem_parts = []
            if mismatches:
                problem_parts.append(f"mismatches={len(mismatches)} first={mismatches[0]}")
            if missing:
                problem_parts.append(f"missing={len(missing)} first={missing[0]}")
            problems.append(f"{spec.name}: " + ", ".join(problem_parts))
    if problems:
        joined = "; ".join(problems)
        raise RuntimeError(
            "Reviewed workbooks do not match the staged P1-P5 ledgers. "
            "Run `python .\\apply_all_visual_review_ledgers.py --write` before rebuilding the database. "
            f"Details: {joined}"
        )


def write_csv(path: Path, rows: list[dict[str, str]], headers: list[str]) -> None:
    with path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=headers, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def worksheet_xml(rows: list[list[object]]) -> str:
    sheet_rows: list[str] = []
    for row_index, row in enumerate(rows, 1):
        cells: list[str] = []
        for col_index_value, value in enumerate(row, 1):
            text = "" if value is None else str(value)
            ref = cell_ref(row_index, col_index_value)
            cells.append(
                f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">'
                f"{html.escape(text)}"
                f"</t></is></c>"
            )
        sheet_rows.append(f'<row r="{row_index}">' + "".join(cells) + "</row>")
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{NS_MAIN}" xmlns:r="{NS_REL}">'
        "<sheetData>"
        + "".join(sheet_rows)
        + "</sheetData></worksheet>"
    )


def write_minimal_xlsx(path: Path, sheets: list[tuple[str, list[list[object]]]]) -> None:
    workbook_sheets: list[str] = []
    rels: list[str] = []
    content_overrides = [
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    for index, (sheet_name, _rows) in enumerate(sheets, 1):
        workbook_sheets.append(f'<sheet name="{html.escape(sheet_name)}" sheetId="{index}" r:id="rId{index}"/>')
        rels.append(
            f'<Relationship Id="rId{index}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{index}.xml"/>'
        )
        content_overrides.append(
            f'<Override PartName="/xl/worksheets/sheet{index}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
    rels.append(
        f'<Relationship Id="rId{len(sheets) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    )

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(content_overrides)
        + "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<workbook xmlns="{NS_MAIN}" xmlns:r="{NS_REL}"><sheets>'
        + "".join(workbook_sheets)
        + "</sheets></workbook>"
    )
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(rels)
        + "</Relationships>"
    )
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<styleSheet xmlns="{NS_MAIN}">'
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
        "</styleSheet>"
    )

    if path.exists():
        path.unlink()
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/styles.xml", styles)
        for index, (_sheet_name, rows) in enumerate(sheets, 1):
            zf.writestr(f"xl/worksheets/sheet{index}.xml", worksheet_xml(rows))


def count_rows(rows: list[dict[str, str]], field: str) -> list[tuple[str, int]]:
    return sorted(Counter(row[field] for row in rows).items(), key=lambda item: (-item[1], item[0]))


def write_summary(rows: list[dict[str, str]], usable: list[dict[str, str]], manual: list[dict[str, str]]) -> None:
    excluded = [row for row in rows if row["final_quality_bucket"] == "excluded"]
    timeout = [row for row in rows if row["final_quality_bucket"] == "system_timeout"]
    lines: list[str] = [
        "# 2024 Assurance Signing Date Database",
        "",
        "Source scope: P1-P5 integrated 2024 assurance-service extraction results.",
        "",
        "## Output Files",
        "",
        f"- All records CSV: `{OUTPUT_ALL_CSV}`",
        f"- Usable signing dates CSV: `{OUTPUT_USABLE_CSV}`",
        f"- Workbook: `{OUTPUT_XLSX}`",
        "",
        "## Record Counts",
        "",
        f"- All assurance-service rows: `{len(rows)}`",
        f"- Usable signing-date rows: `{len(usable)}`",
        f"- Manual-review-needed rows: `{len(manual)}`",
        f"- Excluded rows: `{len(excluded)}`",
        f"- System-timeout rows: `{len(timeout)}`",
        "",
        "## Final Quality Buckets",
        "",
    ]
    lines.extend(f"- `{key}`: {value}" for key, value in count_rows(rows, "final_quality_bucket"))
    lines.extend(["", "## Priority Groups", ""])
    lines.extend(f"- `{key}`: {value}" for key, value in count_rows(rows, "priority_group"))
    lines.extend(["", "## Review Statuses", ""])
    for key, value in count_rows([row for row in rows if row["codex_review_status"]], "codex_review_status"):
        lines.append(f"- `{key}`: {value}")
    lines.extend(
        [
            "",
            "## Notes",
            "",
            "- P4 is defined here as records from the full 2024 extraction workbook that were not selected into the formal visual-review queue and retained `high` extraction status.",
            "- Before this database is built, the script verifies that reviewed Excel workbooks match all staged P1-P5 markdown ledgers.",
            "- For P1/P2/P3/P5 rows, visual-review dates override original extraction dates only when the status is `visual_confirmed` or `visual_corrected`.",
            "- Rows marked as `no_valid_target_statement`, `ghg_assurance_only_excluded`, low-resolution/manual-review, render-blocked, or timeout are preserved in the all-records database but excluded from the usable signing-date sheet.",
        ]
    )
    OUTPUT_SUMMARY.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    validate_reviewed_workbooks_match_ledgers()
    rows = merge_records()
    headers = list(rows[0].keys()) if rows else []
    usable = [row for row in rows if row["final_quality_bucket"] == "usable" and row["final_signing_date"]]
    manual = [row for row in rows if row["final_quality_bucket"] == "manual_review_needed"]
    excluded_or_timeout = [
        row for row in rows if row["final_quality_bucket"] in {"excluded", "system_timeout"}
    ]

    write_csv(OUTPUT_ALL_CSV, rows, headers)
    write_csv(OUTPUT_USABLE_CSV, usable, headers)

    summary_rows = [["metric", "value"]]
    summary_rows.extend(
        [
            ["all_records", len(rows)],
            ["usable_signing_dates", len(usable)],
            ["manual_review_needed", len(manual)],
            ["excluded_or_timeout", len(excluded_or_timeout)],
        ]
    )
    summary_rows.append(["", ""])
    summary_rows.append(["final_quality_bucket", "count"])
    summary_rows.extend([[key, value] for key, value in count_rows(rows, "final_quality_bucket")])
    summary_rows.append(["", ""])
    summary_rows.append(["priority_group", "count"])
    summary_rows.extend([[key, value] for key, value in count_rows(rows, "priority_group")])

    write_minimal_xlsx(
        OUTPUT_XLSX,
        [
            ("database_all_records", [headers] + [[row.get(header, "") for header in headers] for row in rows]),
            ("usable_signing_dates", [headers] + [[row.get(header, "") for header in headers] for row in usable]),
            ("manual_review_needed", [headers] + [[row.get(header, "") for header in headers] for row in manual]),
            ("excluded_or_timeout", [headers] + [[row.get(header, "") for header in headers] for row in excluded_or_timeout]),
            ("summary", summary_rows),
        ],
    )
    write_summary(rows, usable, manual)

    print(f"all_records={len(rows)}")
    print(f"usable_signing_dates={len(usable)}")
    print(f"manual_review_needed={len(manual)}")
    print(f"excluded_or_timeout={len(excluded_or_timeout)}")
    print("quality_counts=" + ", ".join(f"{key}:{value}" for key, value in count_rows(rows, "final_quality_bucket")))
    print("priority_counts=" + ", ".join(f"{key}:{value}" for key, value in count_rows(rows, "priority_group")))
    print(f"output_xlsx={OUTPUT_XLSX}")
    print(f"output_csv={OUTPUT_ALL_CSV}")


if __name__ == "__main__":
    main()
