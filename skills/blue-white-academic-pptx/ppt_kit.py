"""Reusable Blue-White Academic Native Editable PPTX Component Kit.
Provides 16:9 China National Key R&D Program blue-and-white card layouts with forced 微软雅黑 typography.
"""
from __future__ import annotations

from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

FONT_NAME = "微软雅黑"

NAVY = RGBColor(0x16, 0x44, 0x8A)
NAVY_DARK = RGBColor(0x0D, 0x2F, 0x66)
STEEL = RGBColor(0x2B, 0x6C, 0xB0)
CHEVRON_LIGHT = RGBColor(0x60, 0x9B, 0xE2)
ICE_BG = RGBColor(0xED, 0xF4, 0xFC)
ICE_LIGHT = RGBColor(0xF5, 0xF9, 0xFE)
BORDER = RGBColor(0xBF, 0xD4, 0xF2)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
TEXT_DARK = RGBColor(0x1E, 0x29, 0x3B)
TEXT_MUTED = RGBColor(0x47, 0x55, 0x69)
CRIMSON = RGBColor(0xB9, 0x1C, 0x1C)


def set_xml_font(rPr, typeface: str = FONT_NAME) -> None:
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set("typeface", typeface)


def apply_font_to_run(run, size_pt: float, bold: bool, rgb: RGBColor, typeface: str = FONT_NAME) -> None:
    run.font.name = typeface
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = rgb
    set_xml_font(run._r.get_or_add_rPr(), typeface)


def apply_font_to_paragraph(p, size_pt: float = 11.0, typeface: str = FONT_NAME) -> None:
    end_rpr = p._p.find(qn("a:endParaRPr"))
    if end_rpr is None:
        end_rpr = OxmlElement("a:endParaRPr")
        p._p.append(end_rpr)
    end_rpr.set("sz", str(int(round(size_pt * 100))))
    set_xml_font(end_rpr, typeface)


def set_presentation_theme_font(prs: Presentation, typeface: str = FONT_NAME) -> None:
    from lxml import etree

    for rel in prs.slide_master.part.rels.values():
        if "theme" in rel.reltype:
            theme_part = rel.target_part
            root = etree.fromstring(theme_part.blob)
            ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
            for scheme in root.xpath(".//a:majorFont | .//a:minorFont", namespaces=ns):
                for tag in ("a:latin", "a:ea", "a:cs"):
                    node = scheme.find(tag, namespaces=ns)
                    if node is not None:
                        node.set("typeface", typeface)
                for font_el in scheme.findall("a:font", namespaces=ns):
                    if font_el.get("script") in ("Hans", "Hant"):
                        font_el.set("typeface", typeface)
            theme_part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def new_white_slide(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = WHITE
    return slide


def set_shape_no_line(shape) -> None:
    shape.line.fill.background()


def set_shape_border(shape, color: RGBColor = BORDER, width_pt: float = 0.9) -> None:
    shape.line.color.rgb = color
    shape.line.width = Pt(width_pt)


def set_cell_border(cell, border_color: str = "BFD4F2", border_width: str = "6350") -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        ln = OxmlElement(f"a:{edge}")
        ln.set("w", border_width)
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        solidFill = OxmlElement("a:solidFill")
        srgbClr = OxmlElement("a:srgbClr")
        srgbClr.set("val", border_color)
        solidFill.append(srgbClr)
        ln.append(solidFill)
        tcPr.append(ln)


def add_rect(slide, x, y, w, h, fill_rgb=WHITE, border_rgb=BORDER, border_pt=0.9, rounded=True, radius=0.06):
    stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded and sh.adjustments:
        sh.adjustments[0] = radius
    if fill_rgb is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill_rgb
    else:
        sh.fill.background()
    if border_rgb is not None:
        set_shape_border(sh, border_rgb, border_pt)
    else:
        set_shape_no_line(sh)
    sh.shadow.inherit = False
    return sh


def add_rich_textbox(slide, x, y, w, h, paragraphs, blank=False, valign=MSO_ANCHOR.TOP, margin=(0.04, 0.04, 0.04, 0.04)):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left, tf.margin_right, tf.margin_top, tf.margin_bottom = [Inches(m) for m in margin]
    for idx, pspec in enumerate(paragraphs):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = pspec.get("align", PP_ALIGN.LEFT)
        if "space_after" in pspec:
            p.space_after = Pt(pspec["space_after"])
        if "line_spacing" in pspec:
            p.line_spacing = pspec["line_spacing"]
        last_sz = 11.0
        for item in pspec.get("runs", []):
            if len(item) == 3:
                txt, bold, rgb = item
                sz = pspec.get("size", 11.2)
            else:
                txt, sz, bold, rgb = item
            last_sz = sz
            r = p.add_run()
            r.text = "" if blank else txt
            apply_font_to_run(r, sz, bold, rgb)
        apply_font_to_paragraph(p, last_sz)
    return tb


def add_simple_text(slide, x, y, w, h, text, size=12, bold=False, color=TEXT_DARK, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, blank=False):
    return add_rich_textbox(
        slide, x, y, w, h,
        [{"align": align, "runs": [(text, size, bold, color)]}],
        blank=blank, valign=valign, margin=(0.03, 0.03, 0.02, 0.02),
    )


def add_image_fit(slide, img_path: Path | str, x, y, w, h, pad=0.05):
    im = Image.open(img_path)
    iw, ih = im.size
    bx, by, bw, bh = x + pad, y + pad, w - 2 * pad, h - 2 * pad
    scale = min(bw / iw, bh / ih)
    nw, nh = iw * scale, ih * scale
    nx = bx + (bw - nw) / 2.0
    ny = by + (bh - nh) / 2.0
    return slide.shapes.add_picture(str(img_path), Inches(nx), Inches(ny), width=Inches(nw), height=Inches(nh))


def add_header(slide, title: str, badge_text: str = "REPORT", blank: bool = False):
    c1 = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(0.32), Inches(0.20), Inches(0.24), Inches(0.32))
    c1.fill.solid(); c1.fill.fore_color.rgb = NAVY; set_shape_no_line(c1); c1.shadow.inherit = False
    c2 = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(0.50), Inches(0.20), Inches(0.24), Inches(0.32))
    c2.fill.solid(); c2.fill.fore_color.rgb = CHEVRON_LIGHT; set_shape_no_line(c2); c2.shadow.inherit = False
    add_simple_text(slide, 0.80, 0.14, 10.6, 0.44, title, size=20.5, bold=True, color=NAVY, blank=blank)
    add_rect(slide, 11.78, 0.18, 1.22, 0.34, fill_rgb=NAVY, border_rgb=None, rounded=True, radius=0.18)
    add_simple_text(slide, 11.78, 0.18, 1.22, 0.34, badge_text, size=11.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER, blank=blank)
    return add_rect(slide, 0.32, 0.60, 12.69, 0.022, fill_rgb=NAVY, border_rgb=None, rounded=False)


def add_summary_bar(slide, pill_text: str, runs: list[tuple[str, bool, RGBColor]], blank: bool = False):
    add_rect(slide, 0.32, 0.72, 12.69, 0.68, fill_rgb=ICE_LIGHT, border_rgb=BORDER, border_pt=1.0, rounded=True, radius=0.14)
    add_rect(slide, 0.32, 0.72, 1.38, 0.68, fill_rgb=NAVY, border_rgb=None, rounded=True, radius=0.14)
    add_simple_text(slide, 0.32, 0.72, 1.38, 0.68, pill_text, size=13.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER, blank=blank)
    rich_runs = [(t, 11.0, b, c) for (t, b, c) in runs]
    add_rich_textbox(
        slide, 1.80, 0.75, 11.08, 0.62,
        [{"align": PP_ALIGN.LEFT, "line_spacing": 1.22, "runs": rich_runs}],
        blank=blank, valign=MSO_ANCHOR.MIDDLE, margin=(0.04, 0.04, 0.02, 0.02),
    )


def add_footer(slide, text: str, page_num: int, total_pages: int = 12, blank: bool = False):
    add_rect(slide, 0.32, 6.96, 12.69, 0.38, fill_rgb=ICE_BG, border_rgb=None, rounded=True, radius=0.18)
    add_simple_text(slide, 0.48, 6.96, 11.4, 0.38, text, size=11.2, bold=True, color=NAVY, align=PP_ALIGN.CENTER, blank=blank)
    add_rect(slide, 12.02, 7.04, 0.015, 0.22, fill_rgb=STEEL, border_rgb=None, rounded=False)
    add_simple_text(slide, 12.08, 6.96, 0.85, 0.38, f"{page_num:02d} / {total_pages:02d}", size=10.8, bold=True, color=NAVY, align=PP_ALIGN.CENTER, blank=blank)


def add_titled_card(slide, x, y, w, h, title: str, header_h=0.36, body_fill=WHITE, blank=False):
    add_rect(slide, x, y, w, h, fill_rgb=body_fill, border_rgb=BORDER, border_pt=1.0, rounded=True, radius=0.04)
    add_rect(slide, x, y, w, header_h, fill_rgb=NAVY, border_rgb=None, rounded=False)
    add_simple_text(slide, x + 0.08, y, w - 0.16, header_h, title, size=12.0, bold=True, color=WHITE, align=PP_ALIGN.CENTER, blank=blank)


def add_three_top_cards(slide, items, y=1.48, h=1.22, blank=False):
    for idx, (title, runs) in enumerate(items):
        bx = 0.32 + idx * 4.30
        bw = 4.09
        add_rect(slide, bx, y, bw, h, fill_rgb=WHITE, border_rgb=BORDER, border_pt=1.0, rounded=True, radius=0.06)
        add_rect(slide, bx, y, bw, 0.32, fill_rgb=ICE_BG, border_rgb=None, rounded=False)
        add_rect(slide, bx, y, bw, 0.04, fill_rgb=NAVY, border_rgb=None, rounded=False)
        add_simple_text(slide, bx + 0.08, y + 0.02, bw - 0.16, 0.30, title, size=11.0, bold=True, color=NAVY, align=PP_ALIGN.CENTER, blank=blank)
        add_rich_textbox(
            slide, bx + 0.12, y + 0.34, bw - 0.24, h - 0.38,
            [{"size": 10.0, "align": PP_ALIGN.LEFT, "line_spacing": 1.24, "runs": runs}],
            blank=blank, valign=MSO_ANCHOR.MIDDLE, margin=(0.02, 0.02, 0.02, 0.02),
        )


def add_dual_charts(slide, l_title: str, l_img: Path | str, r_title: str, r_img: Path | str, y=2.82, h=4.04, blank=False):
    add_titled_card(slide, 0.32, y, 6.24, h, l_title, header_h=0.34, blank=blank)
    add_image_fit(slide, l_img, 0.35, y + 0.36, 6.18, h - 0.40, pad=0.04)
    add_titled_card(slide, 6.77, y, 6.24, h, r_title, header_h=0.34, blank=blank)
    add_image_fit(slide, r_img, 6.80, y + 0.36, 6.18, h - 0.40, pad=0.04)


def add_academic_table(slide, x, y, w, h, headers, rows, col_widths, highlight_row=None, crimson_col=None, font_size=9.5, blank=False):
    tbl_shape = slide.shapes.add_table(1 + len(rows), len(headers), Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = tbl_shape.table
    for ci, cw in enumerate(col_widths):
        tbl.columns[ci].width = Inches(cw)

    for ci, htext in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid(); cell.fill.fore_color.rgb = NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_cell_border(cell, "16448A", "6350")
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = "" if blank else htext
        apply_font_to_run(r, font_size, True, WHITE)
        apply_font_to_paragraph(p, font_size)

    for ri, rvals in enumerate(rows):
        is_hl = (highlight_row is not None and ri == highlight_row)
        bg = ICE_BG if is_hl else (WHITE if ri % 2 == 0 else ICE_LIGHT)
        for ci, val in enumerate(rvals):
            cell = tbl.cell(ri + 1, ci)
            cell.fill.solid(); cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.05); cell.margin_right = Inches(0.05)
            cell.margin_top = Inches(0.02); cell.margin_bottom = Inches(0.02)
            set_cell_border(cell, "BFD4F2", "6350")
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            r = p.add_run(); r.text = "" if blank else str(val)
            if is_hl and crimson_col is not None and ci in crimson_col:
                color = CRIMSON
            elif is_hl:
                color = NAVY
            else:
                color = TEXT_DARK
            apply_font_to_run(r, font_size, is_hl, color)
            apply_font_to_paragraph(p, font_size)
    return tbl_shape
