from __future__ import annotations

from collections import Counter, defaultdict
from pathlib import Path

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


BASE = Path("production_2024_full_codex_vision")
MASTER = BASE / "assurance_dates_2024_full_codex_vision.xlsx"
OUTPUT = BASE / "formal_result_review_queue.xlsx"

RISKY_CODES = {
    "LOW_CONFIDENCE_DATE",
    "DATE_NOT_REPORT_PLUS_ONE_YEAR",
    "DATE_PAGE_DISTANCE_GT3",
    "SIGNING_MONTH_OUTLIER_LOW_CONTEXT",
}


def issue_parts(row: dict) -> set[str]:
    value = str(row.get("PDF重新搜尋問題代碼") or "")
    return {part.strip() for part in value.split("|") if part.strip()}


def priority(row: dict) -> str:
    issues = issue_parts(row)
    status = str(row.get("狀態") or "")
    has_date = bool(row.get("簽署日期"))
    if row.get("分析樣本") != "Y":
        return "P0_timeout_excluded"
    if status == "review" or issues & RISKY_CODES:
        return "P1_risky_date_or_review"
    if not has_date and status == "ocr_needed":
        return "P2_no_date_visual_needed"
    if not has_date and status == "low":
        return "P3_no_date_low_confidence"
    if has_date and status == "low":
        return "P4_low_confidence_with_date"
    if has_date and status == "medium":
        return "P5_medium_spot_check"
    return "P9_reference"


def load_sheet_rows(wb: openpyxl.Workbook, sheet_name: str) -> list[dict]:
    ws = wb[sheet_name]
    headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    return [dict(zip(headers, values)) for values in ws.iter_rows(min_row=2, values_only=True)]


def autosize_and_style(ws) -> None:
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for column in ws.columns:
        letter = get_column_letter(column[0].column)
        width = 10
        for cell in list(column)[:200]:
            value = "" if cell.value is None else str(cell.value)
            width = max(width, min(80, len(value) + 2))
        ws.column_dimensions[letter].width = width


def add_table(wb: Workbook, name: str, rows: list[dict], columns: list[str], header_names: dict[str, str]) -> None:
    ws = wb.create_sheet(name)
    ws.append([header_names.get(column, column) for column in columns])
    for row in rows:
        ws.append([row.get(column, "") for column in columns])


def main() -> int:
    if not MASTER.exists():
        raise FileNotFoundError(MASTER)

    wb_in = openpyxl.load_workbook(MASTER, read_only=True, data_only=True)
    rows = load_sheet_rows(wb_in, "萃取結果")
    events = load_sheet_rows(wb_in, "診斷批次紀錄")
    wb_in.close()

    image_dirs = {path.name: path for path in BASE.glob("*_review_images") if path.is_dir()}
    all_images = list(BASE.rglob("*.png"))
    images_by_code: dict[str, list[str]] = defaultdict(list)
    for path in all_images:
        code = path.name.split("_", 1)[0]
        if code.isdigit():
            images_by_code[code].append(str(path))

    issue_counter: Counter[str] = Counter()
    for row in rows:
        issue_counter.update(issue_parts(row))

    analysis_counter = Counter(row.get("分析樣本") for row in rows)
    status_counter = Counter(row.get("狀態") for row in rows if row.get("分析樣本") == "Y")

    for row in rows:
        row["_priority"] = priority(row)
        code = str(row.get("公司代碼") or "")
        examples = images_by_code.get(code, [])
        row["_image_count_by_code"] = len(examples)
        row["_image_examples"] = "\n".join(examples[:5])

    queue_rows = [row for row in rows if row["_priority"] != "P9_reference"]
    queue_rows.sort(
        key=lambda row: (
            row["_priority"],
            str(row.get("公司代碼") or ""),
            str(row.get("確信類型") or ""),
            str(row.get("Excel登錄機構") or ""),
        )
    )

    with_date_review = [
        row
        for row in rows
        if row.get("分析樣本") == "Y"
        and row.get("簽署日期")
        and (str(row.get("狀態") or "") in {"low", "review"} or issue_parts(row) & RISKY_CODES)
    ]
    no_date_review = [
        row
        for row in rows
        if row.get("分析樣本") == "Y"
        and not row.get("簽署日期")
        and str(row.get("狀態") or "") in {"low", "ocr_needed", "review", "manual_review"}
    ]
    timeout_rows = [
        row for row in rows if row.get("分析樣本") != "Y" or "PDF_PROCESS_TIMEOUT" in issue_parts(row)
    ]

    wb = Workbook()
    summary = wb.active
    summary.title = "整理摘要"
    summary_rows = [
        ("正式總表", str(MASTER)),
        ("整理產出", str(OUTPUT)),
        ("任務列總數", len(rows)),
        ("分析樣本", analysis_counter.get("Y", 0)),
        ("排除分析樣本", analysis_counter.get("N", 0)),
        ("已取日期_全部", sum(1 for row in rows if row.get("簽署日期"))),
        ("已取日期_分析樣本", sum(1 for row in rows if row.get("分析樣本") == "Y" and row.get("簽署日期"))),
        ("未取日期_分析樣本", sum(1 for row in rows if row.get("分析樣本") == "Y" and not row.get("簽署日期"))),
        ("覆核圖片資料夾", len(image_dirs)),
        ("覆核圖片PNG", len(all_images)),
        ("視覺補判清單列數", len(queue_rows)),
        ("已取日期但需覆核", len(with_date_review)),
        ("未取日期待視覺", len(no_date_review)),
        ("timeout排除", len(timeout_rows)),
    ]
    summary.append(["項目", "數值"])
    for item in summary_rows:
        summary.append(list(item))
    summary.append([])
    summary.append(["狀態(分析樣本)", "筆數"])
    for status, count in status_counter.most_common():
        summary.append([status, count])
    summary.append([])
    summary.append(["優先分類", "筆數"])
    for name, count in Counter(row["_priority"] for row in queue_rows).most_common():
        summary.append([name, count])

    common_columns = [
        "_priority",
        "分析樣本",
        "排除分析原因",
        "公司代碼",
        "公司簡稱",
        "確信類型",
        "有效確信類型",
        "Excel登錄機構",
        "狀態",
        "簽署日期",
        "原始日期文字",
        "確信頁碼",
        "日期頁碼",
        "信心分數",
        "日期分數",
        "抽取方式",
        "PDF重新搜尋問題代碼",
        "需複核原因",
        "視覺複核頁碼",
        "視覺複核情境",
        "候選頁碼Top3",
        "候選日期Top5",
        "診斷批次",
        "診斷批次狀態",
        "_image_count_by_code",
        "_image_examples",
        "PDF檔名",
    ]
    header_names = {
        "_priority": "補判優先分類",
        "_image_count_by_code": "同公司覆核圖數",
        "_image_examples": "覆核圖路徑範例",
    }

    add_table(wb, "視覺補判優先清單", queue_rows, common_columns, header_names)
    add_table(wb, "已取日期但需覆核", with_date_review, common_columns, header_names)
    add_table(wb, "未取日期待視覺", no_date_review, common_columns, header_names)
    add_table(wb, "timeout排除", timeout_rows, common_columns, header_names)

    issue_ws = wb.create_sheet("問題代碼統計")
    issue_ws.append(["問題代碼", "筆數"])
    for code, count in issue_counter.most_common():
        issue_ws.append([code, count])

    status_ws = wb.create_sheet("狀態統計")
    status_ws.append(["狀態", "分析樣本筆數"])
    for status, count in status_counter.most_common():
        status_ws.append([status, count])

    batch_ws = wb.create_sheet("批次統計")
    batch_ws.append(["batch", "codes", "status", "elapsed_seconds", "returncode", "time", "message"])
    for event in events:
        batch_ws.append([
            event.get("batch"),
            event.get("codes"),
            event.get("status"),
            event.get("elapsed_seconds"),
            event.get("returncode"),
            event.get("time"),
            event.get("message"),
        ])

    for worksheet in wb.worksheets:
        autosize_and_style(worksheet)

    wb.save(OUTPUT)
    print(f"output={OUTPUT}")
    print(f"rows={len(rows)}")
    print(f"queue_rows={len(queue_rows)}")
    print(f"with_date_review={len(with_date_review)}")
    print(f"no_date_review={len(no_date_review)}")
    print(f"timeout_rows={len(timeout_rows)}")
    print(f"issues={issue_counter.most_common(20)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
