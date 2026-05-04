from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

import fitz


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Search a PDF text layer for candidate terms.")
    parser.add_argument("pdf", type=Path)
    parser.add_argument("--terms", required=True, help="Comma-separated search terms.")
    parser.add_argument("--start-page", type=int, default=1, help="1-based inclusive page.")
    parser.add_argument("--end-page", type=int, default=None, help="1-based inclusive page.")
    parser.add_argument("--tail-pages", type=int, default=None, help="Limit search to the last N pages.")
    parser.add_argument("--top", type=int, default=40)
    return parser.parse_args()


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    args = parse_args()
    terms = [term.strip() for term in args.terms.split(",") if term.strip()]
    doc = fitz.open(args.pdf)
    if args.tail_pages:
        start = max(1, len(doc) - args.tail_pages + 1)
        end = len(doc)
    else:
        start = max(1, args.start_page)
        end = min(len(doc), args.end_page or len(doc))

    hits: list[dict[str, object]] = []
    for page_no in range(start, end + 1):
        text = doc[page_no - 1].get_text("text")
        counts = {term: text.count(term) for term in terms}
        score = sum(counts.values())
        if score:
            compact = " ".join(text.split())
            hits.append(
                {
                    "page": page_no,
                    "score": score,
                    "counts": counts,
                    "snippet": compact[:500],
                }
            )
    hits.sort(key=lambda item: (int(item["score"]), int(item["page"])), reverse=True)
    print(json.dumps(hits[: args.top], ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
