from __future__ import annotations

import argparse
import datetime as dt
import json
import subprocess
import sys
import time
from collections import Counter, OrderedDict
from pathlib import Path
from typing import Iterable

import openpyxl

import extract_assurance_dates_2024 as extractor


STANDARD_HEADERS = [
    "報告年度",
    "市場別",
    "公司代碼",
    "公司名稱",
    "公司簡稱",
    "確信類型",
    "有效確信類型",
    "Excel登錄機構",
    "Excel登錄準則",
    "會計師意見類型",
    "PDF檔名",
    "PDF總頁數",
    "PDF文字數",
    "附錄起始頁",
    "記憶提示頁碼",
    "記憶命中",
    "記憶類型",
    "確信頁碼",
    "簽署日期",
    "日期頁碼",
    "原始日期文字",
    "命中機構文字",
    "命中標題",
    "命中片段",
    "抽取方式",
    "信心分數",
    "日期分數",
    "狀態",
    "需複核原因",
    "視覺複核頁碼",
    "視覺複核情境",
    "PDF重新搜尋問題代碼",
    "PDF重新搜尋問題",
    "已納入選擇要件",
    "自動處理策略",
    "候選頁碼Top3",
    "候選日期Top5",
]

DIAGNOSTIC_HEADERS = [
    "分析樣本",
    "排除分析原因",
    "診斷批次",
    "診斷批次代碼",
    "診斷批次狀態",
    "診斷批次秒數",
    "診斷批次訊息",
]

ANALYSIS_SAMPLE_COLUMN = "分析樣本"
ANALYSIS_EXCLUDE_REASON_COLUMN = "排除分析原因"
TIMEOUT_ISSUE_CODE = "PDF_PROCESS_TIMEOUT"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Run 2024 assurance extraction diagnostics in small safe batches.")
    parser.add_argument("--list", default="esggenplus_list_2324_rev.xlsx", help="Excel list path.")
    parser.add_argument("--pdf-dir", default="2024", help="PDF directory.")
    parser.add_argument("--year", type=int, default=2024, help="Report year.")
    parser.add_argument("--output-dir", default="diagnostic_2024_batches", help="Directory for batch outputs and state.")
    parser.add_argument("--master-output", default="assurance_dates_2024_diagnostic_all.xlsx", help="Consolidated diagnostic Excel.")
    parser.add_argument("--batch-size", type=int, default=10, help="Number of companies per batch.")
    parser.add_argument("--batch-timeout-seconds", type=int, default=600, help="Timeout for each batch subprocess.")
    parser.add_argument("--single-timeout-seconds", type=int, default=240, help="Timeout for each single-company fallback subprocess.")
    parser.add_argument("--max-batches", type=int, default=None, help="Limit batches for smoke tests.")
    parser.add_argument("--start-batch", type=int, default=1, help="1-based batch number to start from.")
    parser.add_argument("--stop-after-seconds", type=int, default=None, help="Stop gracefully after this many seconds.")
    parser.add_argument("--resume", action="store_true", help="Resume using the diagnostic state file.")
    parser.add_argument("--use-memory", action="store_true", help="Use the extractor memory file. Default is no memory to expose rule gaps.")
    parser.add_argument("--memory-file", default="assurance_date_memory_2024_diagnostic.json", help="Memory file if --use-memory is enabled.")
    parser.add_argument("--render-review-images", action="store_true", help="Render visual review images during batch extraction.")
    parser.add_argument("--review-image-width", type=int, default=2200, help="Rendered image width when --render-review-images is enabled.")
    parser.add_argument("--ocr", action="store_true", help="Pass --ocr to the extractor for low-text appendix/tail pages.")
    parser.add_argument("--ocr-start-ratio", type=float, default=0.45, help="Pass --ocr-start-ratio to the extractor.")
    parser.add_argument("--ocr-language", default="zh-Hant-TW", help="Pass --ocr-language to the extractor.")
    parser.add_argument("--ocr-dpi", type=int, default=200, help="Pass --ocr-dpi to the extractor.")
    parser.add_argument("--progress-every", type=int, default=10, help="Progress interval passed to extractor.")
    return parser.parse_args()


def load_state(path: Path, resume: bool) -> dict:
    if not resume or not path.exists():
        return {
            "version": 1,
            "started_at": dt.datetime.now().isoformat(timespec="seconds"),
            "completed_codes": [],
            "outputs": [],
            "synthetic_rows": [],
            "events": [],
        }
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        data = {}
    data.setdefault("version", 1)
    data.setdefault("started_at", dt.datetime.now().isoformat(timespec="seconds"))
    data.setdefault("completed_codes", [])
    data.setdefault("outputs", [])
    data.setdefault("synthetic_rows", [])
    data.setdefault("events", [])
    return data


def save_state(path: Path, state: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    state["updated_at"] = dt.datetime.now().isoformat(timespec="seconds")
    path.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")


def unique_companies(tasks: list[extractor.AssuranceTask]) -> list[str]:
    seen: set[str] = set()
    codes: list[str] = []
    for task in tasks:
        if task.code in seen:
            continue
        seen.add(task.code)
        codes.append(task.code)
    return codes


def chunks(items: list[str], size: int) -> Iterable[tuple[int, list[str]]]:
    for index in range(0, len(items), size):
        yield index // size + 1, items[index:index + size]


def task_rows_for_code(tasks: list[extractor.AssuranceTask], code: str) -> list[extractor.AssuranceTask]:
    return [task for task in tasks if task.code == code]


def issue_code_parts(row: dict) -> list[str]:
    issue_code = str(row.get("PDF重新搜尋問題代碼") or "").strip()
    return [part.strip() for part in issue_code.split("|") if part.strip()]


def analysis_exclusion_reason(row: dict) -> str:
    if TIMEOUT_ISSUE_CODE in issue_code_parts(row):
        return "PDF_PROCESS_TIMEOUT：已標記為工程處理問題，不納入執行分析樣本"
    return ""


def is_analysis_sample(row: dict) -> bool:
    return not analysis_exclusion_reason(row)


def apply_analysis_sample_policy(row: dict) -> dict:
    reason = analysis_exclusion_reason(row)
    row[ANALYSIS_SAMPLE_COLUMN] = "N" if reason else "Y"
    row[ANALYSIS_EXCLUDE_REASON_COLUMN] = reason
    return row


def normalize_row(row: dict, batch_no: int, batch_codes: list[str], status: str, seconds: float, message: str) -> dict:
    normalized = OrderedDict()
    for header in STANDARD_HEADERS:
        normalized[header] = row.get(header, "")
    normalized["診斷批次"] = batch_no
    normalized["診斷批次代碼"] = ",".join(batch_codes)
    normalized["診斷批次狀態"] = status
    normalized["診斷批次秒數"] = round(seconds, 2)
    normalized["診斷批次訊息"] = message[:500]
    return apply_analysis_sample_policy(dict(normalized))


def synthetic_error_row(
    task: extractor.AssuranceTask,
    batch_no: int,
    batch_codes: list[str],
    issue_code: str,
    issue: str,
    method: str,
    seconds: float,
    message: str,
) -> dict:
    row = OrderedDict((header, "") for header in STANDARD_HEADERS)
    row.update({
        "報告年度": task.report_year,
        "市場別": task.market,
        "公司代碼": task.code,
        "公司名稱": task.company_name,
        "公司簡稱": task.short_name,
        "確信類型": task.assurance_type,
        "有效確信類型": extractor.effective_assurance_type(task),
        "Excel登錄機構": task.org,
        "Excel登錄準則": task.standard,
        "會計師意見類型": task.opinion_type,
        "PDF檔名": task.pdf_path.name,
        "抽取方式": method,
        "信心分數": 0,
        "日期分數": 0,
        "狀態": "error",
        "需複核原因": issue,
        "PDF重新搜尋問題代碼": issue_code,
        "PDF重新搜尋問題": issue,
        "已納入選擇要件": "診斷批次 timeout/錯誤時跳過該筆，不覆蓋既有條件",
        "自動處理策略": "終止該批次或單筆檢核，保留錯誤註記供後續修正",
    })
    return normalize_row(row, batch_no, batch_codes, "synthetic_error", seconds, message)


def command_for_codes(args: argparse.Namespace, codes: list[str], output_path: Path, checkpoint_path: Path, review_dir: Path) -> list[str]:
    command = [
        sys.executable,
        "extract_assurance_dates_2024.py",
        "--list",
        args.list,
        "--pdf-dir",
        args.pdf_dir,
        "--year",
        str(args.year),
        "--codes",
        ",".join(codes),
        "--output",
        str(output_path),
        "--checkpoint",
        str(checkpoint_path),
        "--progress-every",
        str(args.progress_every),
        "--no-learn-memory",
        "--overwrite-review-images",
    ]
    if args.use_memory:
        command.extend(["--memory-file", args.memory_file])
    else:
        command.append("--no-memory")
    if args.render_review_images:
        command.extend(["--review-image-dir", str(review_dir), "--review-image-width", str(args.review_image_width)])
    else:
        command.append("--no-review-images")
    if args.ocr:
        command.extend([
            "--ocr",
            "--ocr-start-ratio",
            str(args.ocr_start_ratio),
            "--ocr-language",
            args.ocr_language,
            "--ocr-dpi",
            str(args.ocr_dpi),
        ])
    return command


def run_extractor(command: list[str], timeout_seconds: int) -> tuple[str, int | None, float, str]:
    started = time.perf_counter()
    try:
        completed = subprocess.run(
            command,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout_seconds,
        )
        elapsed = time.perf_counter() - started
        output = "\n".join(part for part in [completed.stdout, completed.stderr] if part)
        if completed.returncode == 0:
            return "ok", completed.returncode, elapsed, output
        return "failed", completed.returncode, elapsed, output
    except subprocess.TimeoutExpired as exc:
        elapsed = time.perf_counter() - started
        output = "\n".join(str(part or "") for part in [exc.stdout, exc.stderr] if part)
        return "timeout", None, elapsed, output


def append_event(state: dict, event: dict) -> None:
    event.setdefault("time", dt.datetime.now().isoformat(timespec="seconds"))
    state["events"].append(event)


def record_output(state: dict, path: Path, batch_no: int, codes: list[str], status: str, elapsed: float, message: str) -> None:
    resolved = str(path)
    if not any(item.get("path") == resolved for item in state["outputs"]):
        state["outputs"].append({
            "path": resolved,
            "batch": batch_no,
            "codes": codes,
            "status": status,
            "elapsed_seconds": round(elapsed, 2),
            "message": message[:1000],
        })


def collect_rows(state: dict) -> list[dict]:
    rows: list[dict] = []
    for item in state.get("outputs", []):
        path = Path(item["path"])
        if not path.exists():
            continue
        batch_no = int(item.get("batch") or 0)
        codes = list(item.get("codes") or [])
        status = str(item.get("status") or "")
        elapsed = float(item.get("elapsed_seconds") or 0)
        message = str(item.get("message") or "")
        for row in extractor.read_output_rows(path):
            rows.append(normalize_row(row, batch_no, codes, status, elapsed, message))
    rows.extend(apply_analysis_sample_policy(dict(row)) for row in state.get("synthetic_rows", []))
    rows.sort(key=lambda row: (str(row.get("公司代碼", "")), str(row.get("確信類型", "")), str(row.get("Excel登錄機構", ""))))
    return rows


def safe_int(value: object) -> int | None:
    try:
        if value in {None, ""}:
            return None
        return int(value)
    except (TypeError, ValueError):
        return None


def diagnostic_flags(row: dict) -> list[str]:
    flags: list[str] = []
    status = str(row.get("狀態") or "").strip()
    date = str(row.get("簽署日期") or "").strip()
    method = str(row.get("抽取方式") or "").strip()
    issue_code = str(row.get("PDF重新搜尋問題代碼") or "").strip()
    review_pages = str(row.get("視覺複核頁碼") or "").strip()
    assurance_page = safe_int(row.get("確信頁碼"))
    date_page = safe_int(row.get("日期頁碼"))

    if status != "high":
        flags.append("STATUS_NOT_HIGH")
    if not date:
        flags.append("NO_DATE")
    if status in {"low", "review", "ocr_needed", "manual_review", "error"}:
        flags.append(f"STATUS_{status.upper()}")
    if issue_code:
        flags.extend(part for part in issue_code.split("|") if part)
    if review_pages:
        flags.append("HAS_REVIEW_PAGES")
    if method in {"memory_verified", "vision_reviewed"}:
        flags.append(f"METHOD_{method.upper()}")
    if row.get("確信類型") != row.get("有效確信類型"):
        flags.append("EFFECTIVE_TYPE_OVERRIDE")
    if not is_analysis_sample(row):
        flags.append("EXCLUDED_FROM_ANALYSIS_SAMPLE")
    if assurance_page and date_page and abs(date_page - assurance_page) > 3:
        flags.append("DATE_PAGE_DISTANCE_GT3")
    if date and not str(date).startswith("2025-"):
        flags.append("DATE_NOT_REPORT_PLUS_ONE_YEAR")
    return list(dict.fromkeys(flags))


def add_diagnostic_sheets(path: Path, rows: list[dict], state: dict, args: argparse.Namespace, total_tasks: int, total_companies: int) -> None:
    if not path.exists():
        return
    wb = openpyxl.load_workbook(path)

    for sheet_name in ["診斷問題檢視表", "診斷批次紀錄", "分析樣本摘要", "診斷設定"]:
        if sheet_name in wb.sheetnames:
            del wb[sheet_name]

    analysis_rows = [row for row in rows if is_analysis_sample(row)]
    excluded_rows = [row for row in rows if not is_analysis_sample(row)]
    status_counts = Counter(str(row.get("狀態") or "") for row in analysis_rows)
    flag_counts = Counter(flag for row in analysis_rows for flag in diagnostic_flags(row))
    exclusion_counts = Counter(str(row.get(ANALYSIS_EXCLUDE_REASON_COLUMN) or "未填排除原因") for row in excluded_rows)

    issue_ws = wb.create_sheet("診斷問題檢視表")
    issue_headers = [
        "公司代碼",
        "公司簡稱",
        "確信類型",
        "有效確信類型",
        "Excel登錄機構",
        "狀態",
        "簽署日期",
        "確信頁碼",
        "日期頁碼",
        "抽取方式",
        "分析樣本",
        "排除分析原因",
        "診斷旗標",
        "PDF重新搜尋問題代碼",
        "需複核原因",
        "視覺複核頁碼",
        "視覺複核情境",
        "候選頁碼Top3",
        "候選日期Top5",
        "診斷批次",
        "診斷批次狀態",
        "診斷批次訊息",
    ]
    issue_ws.append(issue_headers)
    for row in rows:
        flags = diagnostic_flags(row)
        if not flags:
            continue
        issue_ws.append([
            row.get("公司代碼"),
            row.get("公司簡稱"),
            row.get("確信類型"),
            row.get("有效確信類型"),
            row.get("Excel登錄機構"),
            row.get("狀態"),
            row.get("簽署日期"),
            row.get("確信頁碼"),
            row.get("日期頁碼"),
            row.get("抽取方式"),
            row.get(ANALYSIS_SAMPLE_COLUMN),
            row.get(ANALYSIS_EXCLUDE_REASON_COLUMN),
            "|".join(flags),
            row.get("PDF重新搜尋問題代碼"),
            row.get("需複核原因"),
            row.get("視覺複核頁碼"),
            row.get("視覺複核情境"),
            row.get("候選頁碼Top3"),
            row.get("候選日期Top5"),
            row.get("診斷批次"),
            row.get("診斷批次狀態"),
            row.get("診斷批次訊息"),
        ])
    issue_ws.freeze_panes = "A2"
    issue_ws.auto_filter.ref = issue_ws.dimensions
    extractor.autosize_columns(issue_ws, max_width=90)

    event_ws = wb.create_sheet("診斷批次紀錄")
    event_headers = ["time", "level", "batch", "codes", "status", "elapsed_seconds", "returncode", "message"]
    event_ws.append(event_headers)
    for event in state.get("events", []):
        event_ws.append([event.get(header, "") for header in event_headers])
    event_ws.freeze_panes = "A2"
    event_ws.auto_filter.ref = event_ws.dimensions
    extractor.autosize_columns(event_ws, max_width=90)

    analysis_ws = wb.create_sheet("分析樣本摘要")
    analysis_summary_rows = [
        ("rows_collected_all", len(rows)),
        ("analysis_rows", len(analysis_rows)),
        ("excluded_from_analysis", len(excluded_rows)),
        ("with_date_analysis", sum(1 for row in analysis_rows if row.get("簽署日期"))),
        ("with_date_all", sum(1 for row in rows if row.get("簽署日期"))),
        ("no_date_analysis", sum(1 for row in analysis_rows if not row.get("簽署日期"))),
    ]
    analysis_ws.append(["項目", "數值"])
    for item in analysis_summary_rows:
        analysis_ws.append(list(item))
    analysis_ws.append([])
    analysis_ws.append(["狀態(分析樣本)", "筆數"])
    for key, count in status_counts.most_common():
        analysis_ws.append([key, count])
    analysis_ws.append([])
    analysis_ws.append(["排除分析原因", "筆數"])
    for key, count in exclusion_counts.most_common():
        analysis_ws.append([key, count])
    analysis_ws.freeze_panes = "A2"
    extractor.autosize_columns(analysis_ws, max_width=80)

    setting_ws = wb.create_sheet("診斷設定")
    setting_rows = [
        ("year", args.year),
        ("tasks", total_tasks),
        ("companies", total_companies),
        ("rows_collected_all", len(rows)),
        ("analysis_rows", len(analysis_rows)),
        ("excluded_from_analysis", len(excluded_rows)),
        ("with_date_analysis", sum(1 for row in analysis_rows if row.get("簽署日期"))),
        ("with_date_all", sum(1 for row in rows if row.get("簽署日期"))),
        ("batch_size", args.batch_size),
        ("batch_timeout_seconds", args.batch_timeout_seconds),
        ("single_timeout_seconds", args.single_timeout_seconds),
        ("use_memory", args.use_memory),
        ("render_review_images", args.render_review_images),
        ("completed_codes", len(set(state.get("completed_codes", [])))),
    ]
    setting_ws.append(["項目", "數值"])
    for item in setting_rows:
        setting_ws.append(list(item))
    setting_ws.append([])
    setting_ws.append(["狀態(分析樣本)", "筆數"])
    for key, count in status_counts.most_common():
        setting_ws.append([key, count])
    setting_ws.append([])
    setting_ws.append(["診斷旗標(分析樣本)", "筆數"])
    for key, count in flag_counts.most_common():
        setting_ws.append([key, count])
    setting_ws.append([])
    setting_ws.append(["排除分析原因", "筆數"])
    for key, count in exclusion_counts.most_common():
        setting_ws.append([key, count])
    extractor.autosize_columns(setting_ws, max_width=80)

    wb.save(path)


def write_master(path: Path, rows: list[dict], state: dict, args: argparse.Namespace, started_at: dt.datetime, total_tasks: int, total_companies: int) -> None:
    if not rows:
        return
    elapsed = (dt.datetime.now() - started_at).total_seconds()
    date_rows = [
        {
            "公司代碼": row.get("公司代碼"),
            "公司簡稱": row.get("公司簡稱"),
            "確信類型": row.get("確信類型"),
            "有效確信類型": row.get("有效確信類型"),
            "Excel登錄機構": row.get("Excel登錄機構"),
            "確信頁碼": row.get("確信頁碼"),
            "日期頁碼": row.get("日期頁碼"),
            "簽署日期": row.get("簽署日期"),
            "原始日期文字": row.get("原始日期文字"),
            "狀態": row.get("狀態"),
            "抽取方式": row.get("抽取方式"),
        }
        for row in rows
        if is_analysis_sample(row) and row.get("簽署日期")
    ]
    extractor.write_output(rows, date_rows, path, started_at, elapsed)
    add_diagnostic_sheets(path, rows, state, args, total_tasks, total_companies)


def pdf_stats(tasks: list[extractor.AssuranceTask], codes: list[str]) -> dict[str, tuple[int, float] | None]:
    stats: dict[str, tuple[int, float] | None] = {}
    for code in codes:
        code_tasks = task_rows_for_code(tasks, code)
        if not code_tasks:
            stats[code] = None
            continue
        path = code_tasks[0].pdf_path
        try:
            stat = path.stat()
            stats[code] = (stat.st_size, stat.st_mtime)
        except OSError:
            stats[code] = None
    return stats


def changed_pdf_stats(before: dict[str, tuple[int, float] | None], after: dict[str, tuple[int, float] | None]) -> list[str]:
    changed = []
    for code, before_stat in before.items():
        if before_stat != after.get(code):
            changed.append(code)
    return changed


def main() -> int:
    args = parse_args()
    started_at = dt.datetime.now()
    run_started = time.perf_counter()
    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    state_path = output_dir / "diagnostic_state.json"
    log_path = output_dir / "diagnostic_progress.log"
    master_output = Path(args.master_output)
    if not master_output.is_absolute():
        master_output = output_dir / master_output

    state = load_state(state_path, args.resume)
    tasks = extractor.load_tasks(Path(args.list), Path(args.pdf_dir), args.year)
    companies = unique_companies(tasks)
    total_batches = (len(companies) + args.batch_size - 1) // args.batch_size
    completed_codes = set(state.get("completed_codes", []))
    processed_batches = 0

    def log(message: str) -> None:
        line = f"[{dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {message}"
        print(line, flush=True)
        with log_path.open("a", encoding="utf-8") as handle:
            handle.write(line + "\n")

    log(f"loaded tasks={len(tasks)} companies={len(companies)} batches={total_batches}")

    all_batches = list(chunks(companies, args.batch_size))
    for batch_no, codes in all_batches:
        if batch_no < args.start_batch:
            continue
        if args.max_batches is not None and processed_batches >= args.max_batches:
            break
        if args.stop_after_seconds and time.perf_counter() - run_started >= args.stop_after_seconds:
            log("stop-after-seconds reached; writing current master and exiting gracefully")
            break
        if all(code in completed_codes for code in codes):
            continue

        processed_batches += 1
        code_label = f"{codes[0]}-{codes[-1]}"
        batch_stem = f"batch_{batch_no:04d}_{code_label}"
        batch_output = output_dir / f"{batch_stem}.xlsx"
        checkpoint = output_dir / f"{batch_stem}.checkpoint.jsonl"
        review_dir = output_dir / f"{batch_stem}_review_images"
        before_stats = pdf_stats(tasks, codes)
        command = command_for_codes(args, codes, batch_output, checkpoint, review_dir)
        log(f"batch {batch_no}/{total_batches} start codes={','.join(codes)}")
        status, returncode, elapsed, output = run_extractor(command, args.batch_timeout_seconds)
        after_stats = pdf_stats(tasks, codes)
        changed = changed_pdf_stats(before_stats, after_stats)
        if changed:
            append_event(state, {
                "level": "warning",
                "batch": batch_no,
                "codes": ",".join(changed),
                "status": "PDF_INTEGRITY_CHANGED",
                "elapsed_seconds": round(elapsed, 2),
                "returncode": returncode,
                "message": "PDF file size or LastWriteTime changed during read-only diagnostic run.",
            })

        if status == "ok" and batch_output.exists():
            record_output(state, batch_output, batch_no, codes, status, elapsed, output)
            completed_codes.update(codes)
            state["completed_codes"] = sorted(completed_codes)
            append_event(state, {
                "level": "info",
                "batch": batch_no,
                "codes": ",".join(codes),
                "status": status,
                "elapsed_seconds": round(elapsed, 2),
                "returncode": returncode,
                "message": output[-1000:],
            })
            save_state(state_path, state)
            rows = collect_rows(state)
            write_master(master_output, rows, state, args, started_at, len(tasks), len(companies))
            log(f"batch {batch_no} ok elapsed={elapsed:.1f}s rows={len(rows)} master={master_output}")
            continue

        append_event(state, {
            "level": "warning",
            "batch": batch_no,
            "codes": ",".join(codes),
            "status": status,
            "elapsed_seconds": round(elapsed, 2),
            "returncode": returncode,
            "message": output[-1000:],
        })
        log(f"batch {batch_no} {status}; splitting into single-company runs")

        for code in codes:
            if code in completed_codes:
                continue
            single_stem = f"batch_{batch_no:04d}_{code}"
            single_output = output_dir / f"{single_stem}.xlsx"
            single_checkpoint = output_dir / f"{single_stem}.checkpoint.jsonl"
            single_review_dir = output_dir / f"{single_stem}_review_images"
            single_before = pdf_stats(tasks, [code])
            single_command = command_for_codes(args, [code], single_output, single_checkpoint, single_review_dir)
            single_status, single_returncode, single_elapsed, single_log = run_extractor(single_command, args.single_timeout_seconds)
            single_after = pdf_stats(tasks, [code])
            changed = changed_pdf_stats(single_before, single_after)
            if changed:
                append_event(state, {
                    "level": "warning",
                    "batch": batch_no,
                    "codes": code,
                    "status": "PDF_INTEGRITY_CHANGED",
                    "elapsed_seconds": round(single_elapsed, 2),
                    "returncode": single_returncode,
                    "message": "PDF file size or LastWriteTime changed during read-only diagnostic run.",
                })
            if single_status == "ok" and single_output.exists():
                record_output(state, single_output, batch_no, [code], single_status, single_elapsed, single_log)
                completed_codes.add(code)
                append_event(state, {
                    "level": "info",
                    "batch": batch_no,
                    "codes": code,
                    "status": single_status,
                    "elapsed_seconds": round(single_elapsed, 2),
                    "returncode": single_returncode,
                    "message": single_log[-1000:],
                })
                log(f"single {code} ok elapsed={single_elapsed:.1f}s")
            else:
                issue_code = "PDF_PROCESS_TIMEOUT" if single_status == "timeout" else "PDF_PROCESS_ERROR"
                issue = "診斷單筆檢核 timeout，已終止並跳過該筆檔案" if single_status == "timeout" else "診斷單筆檢核失敗，已跳過該筆檔案"
                for task in task_rows_for_code(tasks, code):
                    state["synthetic_rows"].append(synthetic_error_row(
                        task,
                        batch_no,
                        [code],
                        issue_code,
                        issue,
                        f"diagnostic_{single_status}",
                        single_elapsed,
                        single_log,
                    ))
                completed_codes.add(code)
                append_event(state, {
                    "level": "error",
                    "batch": batch_no,
                    "codes": code,
                    "status": single_status,
                    "elapsed_seconds": round(single_elapsed, 2),
                    "returncode": single_returncode,
                    "message": single_log[-1000:],
                })
                log(f"single {code} {single_status}; synthetic error rows recorded")

            state["completed_codes"] = sorted(completed_codes)
            save_state(state_path, state)
            rows = collect_rows(state)
            write_master(master_output, rows, state, args, started_at, len(tasks), len(companies))

    rows = collect_rows(state)
    if rows:
        write_master(master_output, rows, state, args, started_at, len(tasks), len(companies))
    save_state(state_path, state)
    analysis_rows = [row for row in rows if is_analysis_sample(row)]
    status_counts = Counter(str(row.get("狀態") or "") for row in analysis_rows)
    log(
        f"finished/paused rows={len(rows)} analysis_rows={len(analysis_rows)} "
        f"excluded_analysis={len(rows) - len(analysis_rows)} "
        f"completed_companies={len(set(state.get('completed_codes', [])))}/{len(companies)} "
        f"statuses={dict(status_counts)}"
    )
    log(f"master={master_output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
