from __future__ import annotations

import argparse
from pathlib import Path

from PIL import Image


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Crop and upscale a rendered review image for visual inspection."
    )
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--box", required=True, help="Crop box as left,top,right,bottom fractions.")
    parser.add_argument("--scale", type=float, default=3.0)
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    with Image.open(args.source) as image:
        width, height = image.size
        left, top, right, bottom = [float(part) for part in args.box.split(",")]
        crop_box = (
            round(left * width),
            round(top * height),
            round(right * width),
            round(bottom * height),
        )
        cropped = image.crop(crop_box)
        if args.scale != 1:
            resized = cropped.resize(
                (round(cropped.width * args.scale), round(cropped.height * args.scale)),
                Image.Resampling.LANCZOS,
            )
        else:
            resized = cropped
        args.output.parent.mkdir(parents=True, exist_ok=True)
        resized.save(args.output)


if __name__ == "__main__":
    main()
