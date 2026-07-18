from __future__ import annotations

import argparse
from pathlib import Path

from PIL import Image


# Coordinates measured on the 120-DPI PDF reference. Render the listed Word
# pages at 240 DPI before running this script; the crop boxes are scaled 2x.
CROPS_120_DPI = {
    "figure-word-1-1.png": (5, (175, 110, 875, 1245)),
    "figure-word-gravity.png": (24, (665, 948, 845, 1138)),
    "figure-word-3-2.png": (39, (327, 644, 676, 862)),
    "figure-word-3-3.png": (40, (180, 616, 775, 725)),
    "figure-word-treasure-grade.png": (42, (300, 955, 690, 1155)),
    "figure-word-4-2.png": (47, (145, 1058, 850, 1160)),
    "figure-word-4-6-split.png": (54, (210, 250, 800, 368)),
    "figure-word-4-6-join.png": (55, (145, 645, 850, 758)),
    "figure-word-4-7-simple.png": (57, (280, 1095, 715, 1248)),
    "figure-word-4-7-process.png": (58, (155, 375, 840, 748)),
    "figure-word-4-8.png": (58, (205, 910, 790, 965)),
    "figure-word-4-9.png": (59, (140, 230, 850, 585)),
    "figure-word-4-10.png": (60, (235, 268, 765, 592)),
    "figure-word-4-12.png": (61, (230, 1100, 760, 1185)),
    "figure-word-4-13.png": (62, (200, 191, 850, 287)),
    "figure-word-4-14.png": (62, (200, 676, 850, 806)),
    "figure-word-4-15.png": (64, (130, 180, 850, 985)),
}

COMPOSITES_120_DPI = {
    "figure-word-1-2.png": [
        (7, (150, 380, 842, 1278)),
        (8, (150, 110, 842, 1030)),
    ],
    "figure-word-3-4.png": [
        (40, (180, 853, 775, 1250)),
        (41, (180, 120, 775, 335)),
    ],
    "figure-word-4-3.png": [
        (49, (150, 220, 842, 1255)),
        (50, (150, 116, 842, 1155)),
    ],
}


def scaled(box: tuple[int, int, int, int], factor: int = 2) -> tuple[int, int, int, int]:
    return tuple(value * factor for value in box)  # type: ignore[return-value]


def main() -> None:
    parser = argparse.ArgumentParser(description="Crop Word drawing-layer figures from 240-DPI PDF page renders.")
    parser.add_argument("pages", type=Path, help="Directory containing page-05-05.png style page renders")
    parser.add_argument("output", type=Path, help="Output image directory, normally assets/images")
    args = parser.parse_args()
    args.output.mkdir(parents=True, exist_ok=True)
    for filename, (page, box) in CROPS_120_DPI.items():
        source = args.pages / f"page-{page:02d}-{page:02d}.png"
        if not source.exists():
            raise FileNotFoundError(f"Missing page render: {source}")
        with Image.open(source) as image:
            crop = image.crop(scaled(box))
            crop.save(args.output / filename, optimize=True)
        print(f"{filename}: {crop.width}x{crop.height}")
    for filename, pieces in COMPOSITES_120_DPI.items():
        crops: list[Image.Image] = []
        for page, box in pieces:
            source = args.pages / f"page-{page:02d}-{page:02d}.png"
            if not source.exists():
                raise FileNotFoundError(f"Missing page render: {source}")
            with Image.open(source) as image:
                crops.append(image.crop(scaled(box)).copy())
        width = max(crop.width for crop in crops)
        height = sum(crop.height for crop in crops)
        combined = Image.new("RGB", (width, height), "white")
        y = 0
        for crop in crops:
            combined.paste(crop, ((width - crop.width) // 2, y))
            y += crop.height
        combined.save(args.output / filename, optimize=True)
        print(f"{filename}: {combined.width}x{combined.height}")


if __name__ == "__main__":
    main()
