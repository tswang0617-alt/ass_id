from __future__ import annotations

import argparse
from pathlib import Path

import fitz


def parse_pages(spec: str) -> list[int]:
    pages: list[int] = []
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            start, end = [int(value) for value in part.split("-", 1)]
            pages.extend(range(start, end + 1))
        else:
            pages.append(int(part))
    return sorted(set(pages))


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Render selected 1-based PDF pages to PNG.")
    parser.add_argument("pdf", type=Path)
    parser.add_argument("output_dir", type=Path)
    parser.add_argument("--pages", required=True, help="1-based pages, e.g. 10,12-14.")
    parser.add_argument("--prefix", default=None)
    parser.add_argument("--zoom", type=float, default=2.5)
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    doc = fitz.open(args.pdf)
    matrix = fitz.Matrix(args.zoom, args.zoom)
    args.output_dir.mkdir(parents=True, exist_ok=True)
    prefix = args.prefix or args.pdf.stem
    for page_no in parse_pages(args.pages):
        if page_no < 1 or page_no > len(doc):
            raise ValueError(f"Page {page_no} outside PDF range 1-{len(doc)}")
        pixmap = doc[page_no - 1].get_pixmap(matrix=matrix, alpha=False)
        out = args.output_dir / f"{prefix}_p{page_no:04d}.png"
        pixmap.save(out)
        print(out)


if __name__ == "__main__":
    main()
