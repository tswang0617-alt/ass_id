from __future__ import annotations

import csv
import re
import subprocess
from pathlib import Path


CSV_PATH = Path("production_2024_full_codex_vision") / "p5_visual_review" / "p5_visual_queue.csv"
PDF_ROOT = Path("2024")
OUTPUT_DIR = Path("production_2024_full_codex_vision") / "p5_visual_review" / "renders"
RENDER_SCRIPT = Path("render_pdf_page_winrt.ps1")
WIDTH = "6600"

# p5_visual_queue.csv column positions. Using indices avoids PowerShell header
# encoding ambiguity when invoking the Windows renderer.
SEQ = 0
CODE = 6
COMPANY = 7
TYPE = 9
FALLBACK_TYPE = 8
ASSURANCE_PAGE = 14
DATE_PAGE = 15
VISUAL_REVIEW_PAGE = 21
TOP3_PAGES = 23
PDF_NAME = 30


def parse_pages(*values: str) -> list[int]:
    pages: list[int] = []
    for value in values:
        for match in re.findall(r"\d+", value or ""):
            page = int(match)
            for candidate in (page - 1, page, page + 1):
                if candidate >= 1 and candidate not in pages:
                    pages.append(candidate)
    return pages


def safe_stem(value: str) -> str:
    text = re.sub(r'[\\/:*?"<>|\s]+', "_", value or "")
    return text[:40].strip("_") or "row"


def main() -> int:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    rows = list(csv.reader(CSV_PATH.open(encoding="utf-8-sig", newline="")))
    data_rows = rows[1:]

    rendered = 0
    skipped = 0
    failed = 0
    for row in data_rows:
        seq = int(row[SEQ])
        code = row[CODE]
        company = row[COMPANY]
        assurance_type = row[TYPE] or row[FALLBACK_TYPE]
        pdf_path = PDF_ROOT / row[PDF_NAME]
        if not pdf_path.exists():
            print(f"missing_pdf seq={seq} path={pdf_path}")
            failed += 1
            continue

        pages = parse_pages(row[ASSURANCE_PAGE], row[DATE_PAGE], row[VISUAL_REVIEW_PAGE], row[TOP3_PAGES])
        for page in pages:
            out_name = f"{seq:04d}_{safe_stem(code)}_{safe_stem(company)}_{safe_stem(assurance_type)}_p{page:04d}.png"
            out_path = OUTPUT_DIR / out_name
            if out_path.exists():
                skipped += 1
                continue

            command = [
                "powershell",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(RENDER_SCRIPT),
                "-PdfPath",
                str(pdf_path),
                "-PageNumber",
                str(page),
                "-OutputPath",
                str(out_path),
                "-Width",
                WIDTH,
            ]
            result = subprocess.run(command, text=True, capture_output=True)
            if result.returncode == 0:
                rendered += 1
            else:
                failed += 1
                message = (result.stderr or result.stdout or "").strip().replace("\n", " ")
                print(f"render_failed seq={seq} page={page} message={message}")

    print(f"rendered={rendered}")
    print(f"skipped={skipped}")
    print(f"failed={failed}")
    return 0 if failed == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
