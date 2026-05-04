from __future__ import annotations

import csv
import html
import re
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET


BASE = Path("production_2024_full_codex_vision")
QUEUE_XLSX = BASE / "formal_result_review_queue.xlsx"
OUTPUT_DIR = BASE / "p3_visual_review"
OUTPUT_CSV = OUTPUT_DIR / "p3_visual_queue.csv"
OUTPUT_XLSX = OUTPUT_DIR / "p3_visual_queue.xlsx"
SHEETS_DIR = OUTPUT_DIR / "contact_sheets"
MAX_IMAGES_PER_ROW = 24

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def q(tag: str) -> str:
    return f"{{{NS_MAIN}}}{tag}"


def col_index(col: str) -> int:
    value = 0
    for char in col:
        value = value * 26 + ord(char.upper()) - ord("A") + 1
    return value


def read_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    strings: list[str] = []
    for si in root.findall(q("si")):
        strings.append("".join(t.text or "" for t in si.iter(q("t"))))
    return strings


def read_cell(cell: ET.Element, shared_strings: list[str]) -> str:
    cell_type = cell.get("t")
    if cell_type == "inlineStr":
        return "".join(t.text or "" for t in cell.iter(q("t")))
    v = cell.find(q("v"))
    text = "" if v is None or v.text is None else v.text
    if cell_type == "s" and text:
        return shared_strings[int(text)]
    return text


def read_sheet2_rows() -> list[dict[str, str]]:
    with zipfile.ZipFile(QUEUE_XLSX, "r") as zf:
        shared_strings = read_shared_strings(zf)
        root = ET.fromstring(zf.read("xl/worksheets/sheet2.xml"))
        rows = root.find(q("sheetData")).findall(q("row"))
        header_cells = {}
        for cell in rows[0].findall(q("c")):
            ref = cell.get("r", "")
            col = "".join(ch for ch in ref if ch.isalpha())
            header_cells[col] = read_cell(cell, shared_strings)
        ordered_cols = sorted(header_cells, key=col_index)
        headers = [header_cells[col] for col in ordered_cols]

        output: list[dict[str, str]] = []
        for row in rows[1:]:
            values_by_col: dict[str, str] = {}
            for cell in row.findall(q("c")):
                ref = cell.get("r", "")
                col = "".join(ch for ch in ref if ch.isalpha())
                values_by_col[col] = read_cell(cell, shared_strings)
            output.append({header: values_by_col.get(col, "") for col, header in zip(ordered_cols, headers)})
        return output


def parse_pages(value: object) -> list[int]:
    pages: list[int] = []
    for match in re.findall(r"\d+", str(value or "")):
        page = int(match)
        if page not in pages:
            pages.append(page)
    return pages


def expand_pages(pages: list[int], radius: int = 2) -> list[int]:
    expanded: list[int] = []
    for page in pages:
        for candidate in range(max(1, page - radius), page + radius + 1):
            if candidate not in expanded:
                expanded.append(candidate)
    return expanded


def image_page(path: Path) -> int | None:
    match = re.search(r"_p(\d{4})\.png$", path.name)
    return int(match.group(1)) if match else None


def index_images() -> dict[str, list[Path]]:
    by_code: dict[str, list[Path]] = {}
    for path in BASE.rglob("*.png"):
        code = path.name.split("_", 1)[0]
        if code.isdigit():
            by_code.setdefault(code, []).append(path)
    for paths in by_code.values():
        paths.sort(key=lambda item: item.name)
    return by_code


def row_images(row: dict[str, str], images_by_code: dict[str, list[Path]]) -> list[Path]:
    code = str(row.get("公司代碼") or "")
    effective_type = str(row.get("有效確信類型") or row.get("確信類型") or "")
    all_paths = [path for path in images_by_code.get(code, []) if effective_type and effective_type in path.name]
    if not all_paths:
        all_paths = list(images_by_code.get(code, []))

    explicit_pages = parse_pages(row.get("視覺複核頁碼"))
    if explicit_pages:
        wanted_pages = explicit_pages
    else:
        seed_pages: list[int] = []
        seed_pages.extend(parse_pages(row.get("確信頁碼")))
        seed_pages.extend(parse_pages(row.get("日期頁碼")))
        seed_pages.extend(parse_pages(row.get("候選頁碼Top3")))
        wanted_pages = expand_pages(seed_pages, radius=2)

    selected = [path for path in all_paths if image_page(path) in set(wanted_pages)] if wanted_pages else list(all_paths)
    if not selected:
        selected = list(all_paths)

    def rank(path: Path) -> tuple[int, int, str]:
        page = image_page(path) or 0
        distance = min((abs(page - wanted) for wanted in wanted_pages), default=0)
        return distance, page, path.name

    return sorted(selected, key=rank)[:MAX_IMAGES_PER_ROW]


def safe_stem(value: object) -> str:
    text = str(value or "")
    text = re.sub(r"[\\/:*?\"<>|\s]+", "_", text)
    return text[:40].strip("_") or "row"


def cell_ref(row: int, col: int) -> str:
    letters = ""
    while col:
        col, remainder = divmod(col - 1, 26)
        letters = chr(ord("A") + remainder) + letters
    return f"{letters}{row}"


def worksheet_xml(name: str, rows: list[list[object]]) -> str:
    sheet_rows: list[str] = []
    for r_idx, row in enumerate(rows, 1):
        cells: list[str] = []
        for c_idx, value in enumerate(row, 1):
            text = "" if value is None else str(value)
            ref = cell_ref(r_idx, c_idx)
            cells.append(
                f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">'
                f"{html.escape(text)}"
                f"</t></is></c>"
            )
        sheet_rows.append(f'<row r="{r_idx}">' + "".join(cells) + "</row>")
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<sheetData>"
        + "".join(sheet_rows)
        + "</sheetData></worksheet>"
    )


def write_minimal_xlsx(path: Path, sheets: list[tuple[str, list[list[object]]]]) -> None:
    workbook_sheets = []
    rels = []
    content_overrides = [
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    for idx, (sheet_name, _rows) in enumerate(sheets, 1):
        safe_name = html.escape(sheet_name)
        workbook_sheets.append(f'<sheet name="{safe_name}" sheetId="{idx}" r:id="rId{idx}"/>')
        rels.append(
            f'<Relationship Id="rId{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>'
        )
        content_overrides.append(
            f'<Override PartName="/xl/worksheets/sheet{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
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
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<sheets>"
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
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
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
        for idx, (sheet_name, rows) in enumerate(sheets, 1):
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", worksheet_xml(sheet_name, rows))


def main() -> int:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    SHEETS_DIR.mkdir(parents=True, exist_ok=True)

    source_rows = [row for row in read_sheet2_rows() if row.get("補判優先分類") == "P3_no_date_low_confidence"]
    images_by_code = index_images()

    output_rows: list[dict[str, str]] = []
    for seq, row in enumerate(source_rows, 1):
        images = row_images(row, images_by_code)
        contact_path = SHEETS_DIR / (
            f"{seq:04d}_{safe_stem(row.get('公司代碼'))}_{safe_stem(row.get('公司簡稱'))}_"
            f"{safe_stem(row.get('有效確信類型') or row.get('確信類型'))}.jpg"
        )
        out = dict(row)
        out["視覺工作序號"] = str(seq)
        out["選入圖片數"] = str(len(images))
        out["contact_sheet"] = str(contact_path)
        out["selected_images"] = "\n".join(str(path) for path in images)
        out["selected_images_pipe"] = "|".join(str(path) for path in images)
        out["codex_review_status"] = "pending"
        out["codex_reviewed_date"] = ""
        out["codex_reviewed_page"] = ""
        out["codex_review_note"] = ""
        output_rows.append(out)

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
        "選入圖片數",
        "contact_sheet",
        "selected_images",
        "PDF檔名",
    ]

    with OUTPUT_CSV.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=columns + ["selected_images_pipe"])
        writer.writeheader()
        for row in output_rows:
            writer.writerow({column: row.get(column, "") for column in columns + ["selected_images_pipe"]})

    sheet_rows = [columns]
    sheet_rows.extend([[row.get(column, "") for column in columns] for row in output_rows])
    summary_rows = [
        ["item", "value"],
        ["p3_rows", len(output_rows)],
        ["contact_sheets_dir", str(SHEETS_DIR)],
        ["source_workbook", str(QUEUE_XLSX)],
        ["source_sheet", "sheet2"],
    ]
    write_minimal_xlsx(OUTPUT_XLSX, [("P3_visual_queue", sheet_rows), ("summary", summary_rows)])

    print(f"rows={len(output_rows)}")
    print(f"csv={OUTPUT_CSV}")
    print(f"xlsx={OUTPUT_XLSX}")
    print(f"contact_sheets={SHEETS_DIR}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
