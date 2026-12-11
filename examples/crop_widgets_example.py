r"""Example: Harvest transparent RGBA icons & tight diagram panels from text-free AI slide templates.
Adjust the bounding boxes `(x0, y0, x1, y1)` to match your own 1536x1024 text-free slide images.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "skills" / "blue-white-academic-pptx"))
import widget_kit as wk  # noqa: E402


def main():
    parser = argparse.ArgumentParser(description="Crop clean RGBA icons & diagram panels from a text-free AI slide.")
    parser.add_argument("--input", required=True, help="Path to 1536x1024 text-free AI slide PNG")
    parser.add_argument("--output-dir", default="cropped_widgets", help="Directory to save cropped PNGs")
    parser.add_argument("--box", nargs=4, type=int, required=True, metavar=("X0", "Y0", "X1", "Y1"), help="Crop box")
    parser.add_argument("--mode", choices=["icon-light", "icon-dark", "panel"], default="icon-light")
    parser.add_argument("--name", default="widget_01", help="Output filename stem")
    args = parser.parse_args()

    img = Image.open(args.input)
    box = tuple(args.box)
    if args.mode == "icon-light":
        out_im = wk.crop_icon_to_rgba(img, box)
    elif args.mode == "icon-dark":
        out_im = wk.crop_white_icon_on_dark(img, box)
    else:
        out_im = wk.crop_tight_panel(img, box)

    out_dir = Path(args.output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / f"{args.name}.png"
    out_im.save(out_path)
    print(f"Saved {out_path} ({out_im.size}, mode={out_im.mode})")


if __name__ == "__main__":
    main()
