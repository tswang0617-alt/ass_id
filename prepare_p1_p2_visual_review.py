from __future__ import annotations

import re
from pathlib import Path

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw, ImageFont


BASE = Path("production_2024_full_codex_vision")
QUEUE_XLSX = BASE / "formal_result_review_queue.xlsx"
OUTPUT_DIR = BASE / "p1_p2_visual_review"
OUTPUT_XLSX = OUTPUT_DIR / "p1_p2_visual_queue.xlsx"
SHEETS_DIR = OUTPUT_DIR / "contact_sheets"
MAX_IMAGES_PER_ROW = 24
THUMB_WIDTH = 1000


def load_rows() -> list[dict]:
    wb = openpyxl.load_workbook(QUEUE_XLSX, read_only=True, data_only=True)
    ws = wb["視覺補判優先清單"]
    headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    rows = [dict(zip(headers, values)) for values in ws.iter_rows(min_row=2, values_only=True)]
    wb.close()
    return [row for row in rows if row.get("補判優先分類") in {"P1_risky_date_or_review", "P2_no_date_visual_needed"}]


def parse_pages(value: object) -> list[int]:
    pages: list[int] = []
    for match in re.findall(r"\d+", str(value or "")):
        page = int(match)
        if page not in pages:
            pages.append(page)
    return pages


def expand_pages(pages: list[int], radius: int = 1) -> list[int]:
    expanded: list[int] = []
    for page in pages:
        for candidate in range(max(1, page - radius), page + radius + 1):
            if candidate not in expanded:
                expanded.append(candidate)
    return expanded


def index_images() -> dict[str, list[Path]]:
    by_code: dict[str, list[Path]] = {}
    for path in BASE.rglob("*.png"):
        code = path.name.split("_", 1)[0]
        if not code.isdigit():
            continue
        by_code.setdefault(code, []).append(path)
    for paths in by_code.values():
        paths.sort(key=lambda p: p.name)
    return by_code


def image_page(path: Path) -> int | None:
    match = re.search(r"_p(\d{4})\.png$", path.name)
    return int(match.group(1)) if match else None


def row_images(row: dict, images_by_code: dict[str, list[Path]]) -> list[Path]:
    code = str(row.get("公司代碼") or "")
    assurance_type = str(row.get("有效確信類型") or row.get("確信類型") or "")
    all_paths = [path for path in images_by_code.get(code, []) if assurance_type in path.name]
    if not all_paths:
        all_paths = images_by_code.get(code, [])

    explicit_pages = parse_pages(row.get("視覺複核頁碼"))
    if explicit_pages:
        wanted_pages = explicit_pages
    else:
        seed_pages = []
        seed_pages.extend(parse_pages(row.get("確信頁碼")))
        seed_pages.extend(parse_pages(row.get("日期頁碼")))
        seed_pages.extend(parse_pages(row.get("候選頁碼Top3")))
        wanted_pages = expand_pages(seed_pages, radius=2)

    if wanted_pages:
        wanted = set(wanted_pages)
        selected = [path for path in all_paths if image_page(path) in wanted]
    else:
        selected = list(all_paths)

    if not selected:
        selected = list(all_paths)

    # Keep pages around the likely assurance/date area first, then cap.
    def rank(path: Path) -> tuple[int, int, str]:
        page = image_page(path) or 0
        if wanted_pages:
            distance = min(abs(page - wanted) for wanted in wanted_pages)
        else:
            distance = 0
        return distance, page, path.name

    selected = sorted(selected, key=rank)
    return selected[:MAX_IMAGES_PER_ROW]


def safe_stem(value: object) -> str:
    text = str(value or "")
    text = re.sub(r"[\\/:*?\"<>|\s]+", "_", text)
    return text[:40].strip("_")


def make_contact_sheet(row: dict, seq: int, images: list[Path]) -> Path | None:
    if not images:
        return None
    SHEETS_DIR.mkdir(parents=True, exist_ok=True)
    code = safe_stem(row.get("公司代碼"))
    short = safe_stem(row.get("公司簡稱"))
    kind = safe_stem(row.get("有效確信類型") or row.get("確信類型"))
    out_path = SHEETS_DIR / f"{seq:04d}_{code}_{short}_{kind}.jpg"

    thumbs: list[tuple[Image.Image, str]] = []
    for path in images:
        with Image.open(path) as img:
            img = img.convert("RGB")
            scale = THUMB_WIDTH / img.width
            thumb = img.resize((THUMB_WIDTH, max(1, int(img.height * scale))))
        label = path.name
        thumbs.append((thumb, label))

    label_h = 34
    gap = 16
    width = THUMB_WIDTH + gap * 2
    height = gap + sum(thumb.height + label_h + gap for thumb, _label in thumbs)
    sheet = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(sheet)
    try:
        font = ImageFont.truetype("arial.ttf", 22)
    except OSError:
        font = ImageFont.load_default()

    y = gap
    title = (
        f"{seq:04d} {row.get('公司代碼')} {row.get('公司簡稱')} "
        f"{row.get('有效確信類型')} {row.get('Excel登錄機構')}"
    )
    draw.text((gap, y), title[:95], fill=(0, 0, 0), font=font)
    y += label_h
    for thumb, label in thumbs:
        draw.text((gap, y), label, fill=(0, 0, 0), font=font)
        y += label_h
        sheet.paste(thumb, (gap, y))
        y += thumb.height + gap

    sheet.save(out_path, quality=90)
    return out_path


def autosize(ws) -> None:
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
        width = 10
        for cell in list(column)[:200]:
            value = "" if cell.value is None else str(cell.value)
            width = max(width, min(90, len(value) + 2))
        ws.column_dimensions[get_column_letter(column[0].column)].width = width


def main() -> int:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    rows = load_rows()
    images_by_code = index_images()

    prepared_rows: list[dict] = []
    for seq, row in enumerate(rows, 1):
        images = row_images(row, images_by_code)
        sheet_path = make_contact_sheet(row, seq, images)
        out_row = dict(row)
        out_row["視覺工作序號"] = seq
        out_row["選入圖片數"] = len(images)
        out_row["contact_sheet"] = str(sheet_path or "")
        out_row["selected_images"] = "\n".join(str(path) for path in images)
        out_row["codex_review_status"] = "pending"
        out_row["codex_reviewed_date"] = ""
        out_row["codex_reviewed_page"] = ""
        out_row["codex_review_note"] = ""
        prepared_rows.append(out_row)

    columns = [
        "視覺工作序號",
        "補判優先分類",
        "codex_review_status",
        "codex_reviewed_date",
        "codex_reviewed_page",
        "codex_review_note",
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
        "PDF重新搜尋問題代碼",
        "需複核原因",
        "視覺複核頁碼",
        "視覺複核情境",
        "候選頁碼Top3",
        "候選日期Top5",
        "選入圖片數",
        "contact_sheet",
        "selected_images",
        "PDF檔名",
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "P1_P2視覺工作隊列"
    ws.append(columns)
    for row in prepared_rows:
        ws.append([row.get(column, "") for column in columns])

    summary = wb.create_sheet("摘要")
    summary.append(["項目", "數值"])
    summary.append(["P1_P2總列數", len(prepared_rows)])
    summary.append(["P1列數", sum(1 for row in prepared_rows if row.get("補判優先分類") == "P1_risky_date_or_review")])
    summary.append(["P2列數", sum(1 for row in prepared_rows if row.get("補判優先分類") == "P2_no_date_visual_needed")])
    summary.append(["contact_sheet資料夾", str(SHEETS_DIR)])

    for worksheet in wb.worksheets:
        autosize(worksheet)
    wb.save(OUTPUT_XLSX)

    print(f"output={OUTPUT_XLSX}")
    print(f"contact_sheets={SHEETS_DIR}")
    print(f"rows={len(prepared_rows)}")
    print(f"p1={sum(1 for row in prepared_rows if row.get('補判優先分類') == 'P1_risky_date_or_review')}")
    print(f"p2={sum(1 for row in prepared_rows if row.get('補判優先分類') == 'P2_no_date_visual_needed')}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
