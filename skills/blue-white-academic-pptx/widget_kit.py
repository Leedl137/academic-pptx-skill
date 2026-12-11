r"""Reusable Hybrid AI-Widget & Strict >=14pt Typography Toolkit for Academic PPTX Decks.
Works alongside ppt_kit.py for both Blue-White (#16448A) and Burgundy-White (#7D1419) unified masters.
"""
from __future__ import annotations

import io
from pathlib import Path
import numpy as np
from PIL import Image
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

FONT_NAME = "微软雅黑"
MIN_FONT_PT = 14.0


def set_yahei(
    run,
    size_pt: float,
    bold: bool = False,
    color: RGBColor = RGBColor(0x22, 0x22, 0x26),
    italic: bool = False,
    min_pt: float = MIN_FONT_PT,
):
    """Force Microsoft YaHei across Latin/EA/CS XML nodes with a hard minimum font-size guard."""
    assert size_pt >= min_pt, f"Font size {size_pt} pt violates minimum {min_pt} pt!"
    run.font.name = FONT_NAME
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs", "a:latin"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set("typeface", FONT_NAME)


def crop_icon_to_rgba(img: Image.Image, box: tuple[int, int, int, int], pad: int = 4) -> Image.Image:
    """Crop a colored vector icon on a uniform light background into a crisp anti-aliased RGBA PNG."""
    sub = img.crop(box).convert("RGB")
    arr = np.array(sub)
    corners = np.array([arr[0, 0], arr[0, -1], arr[-1, 0], arr[-1, -1]], dtype=float)
    bg = np.median(corners, axis=0)
    dist = np.linalg.norm(arr.astype(float) - bg[None, None, :], axis=2)
    ys, xs = np.where(dist > 28)
    if len(ys) == 0:
        return sub.convert("RGBA")
    y0, y1 = max(0, int(ys.min()) - pad), min(arr.shape[0], int(ys.max()) + pad + 1)
    x0, x1 = max(0, int(xs.min()) - pad), min(arr.shape[1], int(xs.max()) + pad + 1)
    sub_c = arr[y0:y1, x0:x1]
    alpha = np.clip((dist[y0:y1, x0:x1] - 14.0) / 32.0 * 255.0, 0, 255).astype(np.uint8)
    return Image.fromarray(np.dstack([sub_c, alpha]), mode="RGBA")


def crop_white_icon_on_dark(img: Image.Image, box: tuple[int, int, int, int], pad: int = 4) -> Image.Image:
    """Crop a white vector icon on a dark header bar into a crisp transparent RGBA PNG."""
    sub = img.crop(box).convert("RGB")
    arr = np.array(sub)
    corners = np.array([arr[0, 0], arr[0, -1], arr[-1, 0], arr[-1, -1]], dtype=float)
    bg = np.median(corners, axis=0)
    dist = np.linalg.norm(arr.astype(float) - bg[None, None, :], axis=2)
    ys, xs = np.where(dist > 35)
    if len(ys) == 0:
        return sub.convert("RGBA")
    y0, y1 = max(0, int(ys.min()) - pad), min(arr.shape[0], int(ys.max()) + pad + 1)
    x0, x1 = max(0, int(xs.min()) - pad), min(arr.shape[1], int(xs.max()) + pad + 1)
    sub_c = arr[y0:y1, x0:x1]
    alpha = np.clip((dist[y0:y1, x0:x1] - 20.0) / 45.0 * 255.0, 0, 255).astype(np.uint8)
    return Image.fromarray(np.dstack([np.full_like(sub_c, 255), alpha]), mode="RGBA")


def crop_tight_panel(img: Image.Image, box: tuple[int, int, int, int], pad: int = 8) -> Image.Image:
    """Tightly crop an AI vector diagram panel from a uniform background."""
    sub = img.crop(box).convert("RGB")
    arr = np.array(sub)
    bg = np.median(np.array([arr[2, 2], arr[2, -3], arr[-3, 2], arr[-3, -3]], dtype=float), axis=0)
    dist = np.linalg.norm(arr.astype(float) - bg[None, None, :], axis=2)
    ys, xs = np.where(dist > 18)
    if len(ys) == 0:
        return sub
    y0, y1 = max(0, int(ys.min()) - pad), min(arr.shape[0], int(ys.max()) + pad + 1)
    x0, x1 = max(0, int(xs.min()) - pad), min(arr.shape[1], int(xs.max()) + pad + 1)
    return sub.crop((x0, y0, x1, y1))


def _trim_white(im: Image.Image, pad: int = 10) -> Image.Image:
    arr = np.array(im)
    non_white = (arr[:, :, 0] < 248) | (arr[:, :, 1] < 248) | (arr[:, :, 2] < 248)
    ys, xs = np.where(non_white)
    if len(ys) == 0:
        return im
    H, W, _ = arr.shape
    return im.crop((max(0, int(xs.min()) - pad), max(0, int(ys.min()) - pad), min(W, int(xs.max()) + pad + 1), min(H, int(ys.max()) + pad + 1)))


def prepare_figure_bytes(fig_path: Path, pad: int = 10, vertical_restack: bool = False) -> tuple[io.BytesIO, int, int]:
    """Trim outer white margins of a 300-DPI matplotlib figure; optionally split a wide 1x2 plot along
    the widest contiguous pure-white center gap and restack it cleanly 2x1 vertically (preserving all y-labels)."""
    im = Image.open(fig_path).convert("RGB")
    if vertical_restack:
        arr = np.array(im)
        H, W, _ = arr.shape
        col_nw = ((arr[:, :, 0] < 248) | (arr[:, :, 1] < 248) | (arr[:, :, 2] < 248)).sum(axis=0)
        runs, in_z, s = [], False, 0
        lo, hi = int(W * 0.44), int(W * 0.56)
        for x in range(lo, hi):
            if col_nw[x] == 0 and not in_z:
                in_z, s = True, x
            elif col_nw[x] > 0 and in_z:
                in_z = False
                runs.append((s, x - 1, x - s))
        if in_z:
            runs.append((s, hi - 1, hi - s))
        if runs:
            best = max(runs, key=lambda r: r[2])
            split_x = (best[0] + best[1]) // 2
            top_p = _trim_white(im.crop((0, 0, split_x, H)), pad=pad)
            bot_p = _trim_white(im.crop((split_x, 0, W, H)), pad=pad)
            gap = 24
            cw = max(top_p.width, bot_p.width)
            ch = top_p.height + gap + bot_p.height
            stacked = Image.new("RGB", (cw, ch), (255, 255, 255))
            stacked.paste(top_p, ((cw - top_p.width) // 2, 0))
            stacked.paste(bot_p, ((cw - bot_p.width) // 2, top_p.height + gap))
            im = stacked
        else:
            im = _trim_white(im, pad=pad)
    else:
        im = _trim_white(im, pad=pad)
    buf = io.BytesIO()
    im.save(buf, format="PNG", optimize=False)
    buf.seek(0)
    return buf, im.width, im.height


def embed_picture_fit(slide, img_source, left_in: float, top_in: float, width_in: float, height_in: float, img_w: int, img_h: int):
    """Embed a picture centered inside a box while strictly preserving aspect ratio."""
    ar = img_w / float(img_h)
    box_ar = width_in / float(height_in)
    if ar > box_ar:
        pw, ph = width_in, width_in / ar
        pl, pt = left_in, top_in + (height_in - ph) / 2.0
    else:
        ph, pw = height_in, height_in * ar
        pl, pt = left_in + (width_in - pw) / 2.0, top_in
    return slide.shapes.add_picture(img_source, Inches(pl), Inches(pt), Inches(pw), Inches(ph))
