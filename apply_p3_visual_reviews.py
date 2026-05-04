from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import re
import shutil
import sys
import zipfile
import xml.etree.ElementTree as ET


BASE_DIR = Path("production_2024_full_codex_vision") / "p3_visual_review"
WORKBOOK_PATH = BASE_DIR / "p3_visual_reviewed.xlsx"
LEDGER_PATH = Path("P3_EXCEL_WRITEBACK_LEDGER_2026-05-04.md")
SHEET_PATH = "xl/worksheets/sheet1.xml"

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_XML = "http://www.w3.org/XML/1998/namespace"

ET.register_namespace("", NS_MAIN)
ET.register_namespace("r", NS_REL)


def q(tag: str) -> str:
    return f"{{{NS_MAIN}}}{tag}"


@dataclass(frozen=True)
class ReviewUpdate:
    seq: int
    status: str
    reviewed_date: str | None
    reviewed_page: int | None
    note: str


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


def cell_col(ref: str) -> int:
    letters = "".join(ch for ch in ref if ch.isalpha())
    return col_index(letters)


def read_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    return ["".join(t.text or "" for t in si.iter(q("t"))) for si in root.findall(q("si"))]


def read_cell_text(cell: ET.Element, shared_strings: list[str]) -> str:
    cell_type = cell.get("t")
    if cell_type == "inlineStr":
        return "".join(t.text or "" for t in cell.iter(q("t")))
    value = cell.find(q("v"))
    text = "" if value is None or value.text is None else value.text
    if cell_type == "s" and text:
        return shared_strings[int(text)]
    return text


def set_inline_string(cell: ET.Element, value: str | int | None) -> None:
    for child in list(cell):
        cell.remove(child)
    cell.set("t", "inlineStr")
    inline = ET.SubElement(cell, q("is"))
    text = ET.SubElement(inline, q("t"))
    text.set(f"{{{NS_XML}}}space", "preserve")
    text.text = "" if value is None else str(value)


def ensure_cell(row: ET.Element, ref: str) -> ET.Element:
    for cell in row.findall(q("c")):
        if cell.get("r") == ref:
            return cell

    new_cell = ET.Element(q("c"), {"r": ref})
    target_col = cell_col(ref)
    cells = row.findall(q("c"))
    for idx, cell in enumerate(cells):
        if cell_col(cell.get("r", "")) > target_col:
            row.insert(idx, new_cell)
            return new_cell
    row.append(new_cell)
    return new_cell


def parse_ledger() -> dict[int, ReviewUpdate]:
    updates: dict[int, ReviewUpdate] = {}
    for line in LEDGER_PATH.read_text(encoding="utf-8").splitlines():
        if not re.match(r"^\|\s*\d+\s*\|", line):
            continue
        parts = [part.strip() for part in line.strip().strip("|").split("|", 6)]
        if len(parts) != 7:
            raise RuntimeError(f"Unable to parse ledger row: {line}")
        seq = int(parts[0])
        date = parts[4] or None
        page = int(parts[5]) if parts[5] else None
        updates[seq] = ReviewUpdate(
            seq=seq,
            status=parts[3],
            reviewed_date=date,
            reviewed_page=page,
            note=parts[6],
        )

    expected = set(range(1, 451))
    actual = set(updates)
    if actual != expected:
        missing = sorted(expected - actual)
        extra = sorted(actual - expected)
        raise RuntimeError(f"Ledger seq mismatch. Missing={missing[:10]} Extra={extra[:10]}")
    return updates


def worksheet_root(zf: zipfile.ZipFile) -> ET.Element:
    return ET.fromstring(zf.read(SHEET_PATH))


def header_map(root: ET.Element, shared_strings: list[str]) -> dict[str, int]:
    sheet_data = root.find(q("sheetData"))
    if sheet_data is None:
        raise RuntimeError("sheetData not found in worksheet.")
    first_row = sheet_data.find(q("row"))
    if first_row is None:
        raise RuntimeError("Header row not found in worksheet.")

    headers: dict[str, int] = {}
    for cell in first_row.findall(q("c")):
        ref = cell.get("r", "")
        headers[read_cell_text(cell, shared_strings)] = cell_col(ref)
    return headers


def validate_headers(headers: dict[str, int]) -> None:
    required = {
        "視覺工作序號": 1,
        "codex_review_status": 3,
        "codex_reviewed_date": 4,
        "codex_reviewed_page": 5,
        "codex_review_note": 6,
    }
    for header, expected_col in required.items():
        actual_col = headers.get(header)
        if actual_col != expected_col:
            raise RuntimeError(f"Header {header!r} expected column {expected_col}, got {actual_col}.")


def apply_updates(root: ET.Element, shared_strings: list[str], updates: dict[int, ReviewUpdate]) -> list[int]:
    headers = header_map(root, shared_strings)
    validate_headers(headers)

    sheet_data = root.find(q("sheetData"))
    if sheet_data is None:
        raise RuntimeError("sheetData not found in worksheet.")

    written: list[int] = []
    seq_col = headers["視覺工作序號"]
    for row in sheet_data.findall(q("row"))[1:]:
        row_number = int(row.get("r", "0"))
        seq_ref = cell_ref(row_number, seq_col)
        seq_cell = next((cell for cell in row.findall(q("c")) if cell.get("r") == seq_ref), None)
        if seq_cell is None:
            continue
        seq_text = read_cell_text(seq_cell, shared_strings).strip()
        if not seq_text.isdigit():
            continue
        seq = int(seq_text)
        update = updates.get(seq)
        if update is None:
            continue

        set_inline_string(ensure_cell(row, cell_ref(row_number, headers["codex_review_status"])), update.status)
        set_inline_string(ensure_cell(row, cell_ref(row_number, headers["codex_reviewed_date"])), update.reviewed_date)
        set_inline_string(ensure_cell(row, cell_ref(row_number, headers["codex_reviewed_page"])), update.reviewed_page)
        set_inline_string(ensure_cell(row, cell_ref(row_number, headers["codex_review_note"])), update.note)
        written.append(seq)

    if set(written) != set(updates):
        missing = sorted(set(updates) - set(written))
        extra = sorted(set(written) - set(updates))
        raise RuntimeError(f"Written seq mismatch. Missing={missing[:10]} Extra={extra[:10]}")
    return written


def write_workbook(updated_sheet_xml: bytes) -> Path:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = WORKBOOK_PATH.with_name(f"{WORKBOOK_PATH.stem}.before_p3_writeback_{timestamp}{WORKBOOK_PATH.suffix}")
    temp_path = WORKBOOK_PATH.with_name(f"{WORKBOOK_PATH.stem}.tmp_p3_writeback{WORKBOOK_PATH.suffix}")

    shutil.copy2(WORKBOOK_PATH, backup_path)
    if temp_path.exists():
        temp_path.unlink()

    with zipfile.ZipFile(WORKBOOK_PATH, "r") as src, zipfile.ZipFile(temp_path, "w", compression=zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            if item.filename == SHEET_PATH:
                dst.writestr(item, updated_sheet_xml)
            else:
                dst.writestr(item, src.read(item.filename))

    temp_path.replace(WORKBOOK_PATH)
    return backup_path


def read_back() -> tuple[dict[int, ReviewUpdate], Counter[str]]:
    with zipfile.ZipFile(WORKBOOK_PATH, "r") as zf:
        shared_strings = read_shared_strings(zf)
        root = worksheet_root(zf)
        headers = header_map(root, shared_strings)
        validate_headers(headers)
        sheet_data = root.find(q("sheetData"))
        if sheet_data is None:
            raise RuntimeError("sheetData not found in worksheet.")

        found: dict[int, ReviewUpdate] = {}
        counts: Counter[str] = Counter()
        for row in sheet_data.findall(q("row"))[1:]:
            row_number = int(row.get("r", "0"))
            values: dict[str, str] = {}
            for key, col in headers.items():
                ref = cell_ref(row_number, col)
                cell = next((item for item in row.findall(q("c")) if item.get("r") == ref), None)
                values[key] = "" if cell is None else read_cell_text(cell, shared_strings)
            seq_text = values["視覺工作序號"].strip()
            if not seq_text.isdigit():
                continue
            seq = int(seq_text)
            status = values["codex_review_status"].strip()
            if not status or status == "pending":
                continue
            page_text = values["codex_reviewed_page"].strip()
            page = int(page_text) if page_text else None
            update = ReviewUpdate(
                seq=seq,
                status=status,
                reviewed_date=values["codex_reviewed_date"].strip() or None,
                reviewed_page=page,
                note=values["codex_review_note"].strip(),
            )
            found[seq] = update
            counts[status] += 1
        return found, counts


def main() -> None:
    updates = parse_ledger()
    with zipfile.ZipFile(WORKBOOK_PATH, "r") as zf:
        shared_strings = read_shared_strings(zf)
        root = worksheet_root(zf)
        written = apply_updates(root, shared_strings, updates)
        updated_sheet_xml = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    backup_path = write_workbook(updated_sheet_xml)

    found, counts = read_back()
    mismatches = {
        seq: (updates[seq], found.get(seq))
        for seq in updates
        if found.get(seq) != updates[seq]
    }
    if mismatches:
        first_seq = min(mismatches)
        raise RuntimeError(f"Read-back mismatch at seq {first_seq}: {mismatches[first_seq]}")

    print(f"backup={backup_path}")
    print(f"written_rows={len(written)}")
    print(f"readback_rows={len(found)}")
    print("status_counts=" + ", ".join(f"{key}:{counts[key]}" for key in sorted(counts)))
    for seq in (1, 14, 435, 441, 442, 450):
        print(f"sample_{seq}={found[seq]}")


if __name__ == "__main__":
    if "--allow-individual-writeback" not in sys.argv:
        raise SystemExit(
            "Individual P3 Excel writeback is disabled by the current ledger-first workflow. "
            "Stage results in markdown ledgers, then run `python .\\apply_all_visual_review_ledgers.py --write` "
            "after P1-P5 are complete. Use --allow-individual-writeback only for explicit legacy recovery."
        )
    sys.argv.remove("--allow-individual-writeback")
    main()
