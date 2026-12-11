r"""Standalone Quickstart Demo: Build a 3-slide 100% Natively Editable Academic Defense PPTX
using the bundled `widget_kit.py` (Burgundy-White unified chrome + >= 14 pt Microsoft YaHei).
Run:
    python examples/quickstart_demo.py
"""
from __future__ import annotations

import sys
from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "skills" / "blue-white-academic-pptx"))
import widget_kit as wk  # noqa: E402

SLIDE_W_IN, SLIDE_H_IN = 13.5, 9.0
IMG_W, IMG_H = 1536.0, 1024.0

C_BURG = RGBColor(0x7D, 0x14, 0x19)
C_BURG_DARK = RGBColor(0x63, 0x0E, 0x12)
C_BURG_LIGHT = RGBColor(0xB3, 0x54, 0x59)
C_TEXT = RGBColor(0x22, 0x22, 0x26)
C_MUTED = RGBColor(0x4E, 0x4E, 0x56)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_BLUSH = RGBColor(0xFB, 0xF5, 0xF5)
C_TAB_BG = RGBColor(0xFA, 0xF2, 0xF2)
C_TAB_TXT = RGBColor(0x6E, 0x28, 0x2C)
C_BORDER = RGBColor(0xD8, 0xC4, 0xC4)

TABS = ["研究背景", "核心挑战", "研究方法", "实验结果", "总结展望"]


def px_x(px: float) -> Inches:
    return Inches((px / IMG_W) * SLIDE_W_IN)


def px_y(px: float) -> Inches:
    return Inches((px / IMG_H) * SLIDE_H_IN)


def add_rect(slide, x0, y0, x1, y1, fill, line=None, line_pt=0.8):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px_x(x0), px_y(y0), px_x(x1 - x0), px_y(y1 - y0))
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(line_pt)
    return sh


def add_poly(slide, pts, fill):
    b = slide.shapes.build_freeform(px_x(pts[0][0]), px_y(pts[0][1]))
    b.add_line_segments([(px_x(x), px_y(y)) for x, y in pts[1:]], close=True)
    sh = b.convert_to_shape()
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    sh.line.fill.background()
    return sh


def add_tb(slide, x0, y0, x1, y1, text, size=14.5, bold=False, color=C_TEXT, align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(px_x(x0), px_y(y0), px_x(x1 - x0), px_y(y1 - y0))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = 1.25
    r = p.add_run()
    r.text = text
    wk.set_yahei(r, size, bold=bold, color=color)
    return tb


def add_unified_chrome(slide, tab_idx: int, page_num: int, total: int, title: str, project: str = "Academic Demo"):
    add_rect(slide, 0, 0, 1536, 1024, C_WHITE)
    add_rect(slide, 0, 84, 1536, 87, C_BURG)
    for i, name in enumerate(TABS):
        tx0 = 24 + i * 196
        act = i == tab_idx
        sh = add_rect(slide, tx0, 16, tx0 + 186, 68, C_BURG if act else C_TAB_BG)
        tf = sh.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = name
        wk.set_yahei(r, 14.5, bold=True, color=C_WHITE if act else C_TAB_TXT)

    add_tb(slide, 1140, 14, 1516, 70, project, size=18.5, bold=True, color=C_BURG, align=PP_ALIGN.RIGHT)

    # Unified slanted '//' title ribbon
    rx0, ry0, rx1, ry1, sl = 24, 102, 980, 160, 22
    add_poly(slide, [(rx0, ry0), (rx1, ry0), (rx1 - sl, ry1), (rx0, ry1)], C_BURG)
    add_poly(slide, [(rx1 + 10, ry0), (rx1 + 24, ry0), (rx1 + 24 - sl, ry1), (rx1 + 10 - sl, ry1)], C_BURG)
    add_poly(slide, [(rx1 + 32, ry0), (rx1 + 42, ry0), (rx1 + 42 - sl, ry1), (rx1 + 32 - sl, ry1)], C_BURG_LIGHT)
    add_tb(slide, rx0 + 18, ry0, rx1 - 24, ry1, title, size=20.5, bold=True, color=C_WHITE)

    # Bottom footer + angled page corner
    add_rect(slide, 0, 992, 1396, 1002, C_BURG)
    add_poly(slide, [(1408, 966), (1536, 966), (1536, 1024), (1378, 1024)], C_BURG)
    add_tb(slide, 1404, 968, 1530, 1022, f"{page_num:02d}/{total:02d}", size=14.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)


def main():
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W_IN)
    prs.slide_height = Inches(SLIDE_H_IN)
    blank = prs.slide_layouts[6]

    # Slide 1: Clean Dignified Cover (Title + Presenter ONLY)
    s1 = prs.slides.add_slide(blank)
    add_rect(s1, 0, 0, 1536, 1024, C_WHITE)
    add_rect(s1, 0, 0, 34, 1024, C_BURG)
    add_rect(s1, 0, 908, 1536, 1024, C_BURG)
    add_rect(s1, 108, 168, 660, 226, C_BURG)
    add_tb(s1, 108, 168, 660, 226, "课程项目 / 学术研究期末答辩模板", size=19, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    add_tb(s1, 108, 270, 1380, 440, "基于统一矢量母版与讲解人逻辑的\n高可读性学术答辩演示文稿", size=40, bold=True, color=C_BURG_DARK)
    add_rect(s1, 108, 490, 760, 495, C_BURG)
    add_tb(s1, 108, 520, 1280, 580, "全原生微软雅黑（硬保底 ≥ 14 pt）· 像素级统一组件 · 300-DPI 真实实验图嵌入", size=17, bold=True, color=C_MUTED)
    add_rect(s1, 108, 646, 116, 816, C_BURG)
    add_tb(s1, 136, 646, 980, 816, "答 辩 人：Your Name（点击修改）\n所属课程：学术研究与工程实践\n汇报日期：2026 年 12 月", size=18.5, bold=False, color=C_TEXT)
    add_tb(s1, 20, 908, 1516, 1024, "Academic Native Editable PPTX Skill  ·  MIT Open Source", size=16.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    s1.notes_slide.notes_text_frame.text = "【0:00-0:30 封面】各位老师同学大家好，今天向大家汇报我们的研究成果。"

    # Slide 2: Speaker-Perspective Background (Pain Point -> Goal)
    s2 = prs.slides.add_slide(blank)
    add_unified_chrome(s2, 0, 2, 3, "1.1 研究背景：先讲现实痛点，再引出核心目标")
    add_rect(s2, 24, 184, 748, 940, C_BLUSH, line=C_BORDER)
    add_rect(s2, 24, 184, 748, 236, C_BURG)
    add_tb(s2, 40, 184, 736, 236, "为什么要做：听众一听就懂的现实痛点", size=17, bold=True, color=C_WHITE)
    add_tb(s2, 42, 256, 730, 916,
           "●  痛点一（场景冲突）：直接从业务场景切入，避免一上来就堆砌冷冰冰的数据集行数与代码字段名。\n\n"
           "●  痛点二（现有方案局限）：清晰指出传统静态阈值或被动告警为什么失效，为后文模型设计做好铺垫。\n\n"
           "●  核心目标：拆解为 2–3 个层层递进、可量化验证的研究任务。",
           size=15.5, color=C_TEXT)

    add_rect(s2, 780, 184, 1512, 940, C_WHITE, line=C_BORDER)
    add_rect(s2, 780, 184, 1512, 236, C_BURG)
    add_tb(s2, 796, 184, 1496, 236, "图 1：在此嵌入 300-DPI 真实探索性分析图表", size=17, bold=True, color=C_WHITE)
    add_tb(s2, 820, 480, 1472, 660, "使用 widget_kit.prepare_figure_bytes()\n自动裁边并保持原始纵横比精准嵌入", size=16, bold=True, color=C_MUTED, align=PP_ALIGN.CENTER)
    s2.notes_slide.notes_text_frame.text = "【0:30-1:20 背景】先从现实痛点讲起，让听众迅速建立共鸣，再引出我们的三大目标。"

    # Slide 3: Quantitative Results & Takeaway
    s3 = prs.slides.add_slide(blank)
    add_unified_chrome(s3, 3, 3, 3, "2.1 实测对比：全量字号 ≥ 14 pt 的原生可编辑表格")
    add_rect(s3, 24, 184, 1512, 940, C_BLUSH, line=C_BORDER)
    add_rect(s3, 24, 184, 1512, 236, C_BURG)
    add_tb(s3, 40, 184, 1496, 236, "方法对比摘要（所有单元格严格满足 ≥ 14 pt 微软雅黑）", size=17, bold=True, color=C_WHITE)
    tbl = s3.shapes.add_table(4, 4, px_x(44), px_y(264), px_x(1448), px_y(540)).table
    data = [
        ["方法路线", "核心机制", "关键指标", "讲解人结论"],
        ["路线 A：经典基线", "标准化 + 阈值寻优", "基准参考", "快速摸清任务难度边界"],
        ["路线 B：集成主力", "并行降方差 / 串行降偏差", "显著提升", "攻克非线性与长尾分布"],
        ["路线 C：表征融合", "降维聚类 + 异构互补", "全场最优", "实现 1+1>2 与可解释落地"],
    ]
    for r_i, row in enumerate(data):
        for c_i, val in enumerate(row):
            cell = tbl.cell(r_i, c_i)
            cell.fill.solid()
            cell.fill.fore_color.rgb = C_BURG if r_i == 0 else (C_WHITE if r_i % 2 else C_TAB_BG)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if c_i != 3 else PP_ALIGN.LEFT
            run = p.add_run()
            run.text = val
            wk.set_yahei(run, 15.0 if r_i == 0 else 14.5, bold=(r_i == 0 or c_i == 0), color=C_WHITE if r_i == 0 else C_TEXT)
    add_tb(s3, 44, 836, 1492, 916, "★ 一句话总结：统一矢量母版确保跨页零漂移，大字号确保教室后排清晰可读。", size=15.5, bold=True, color=C_BURG)
    s3.notes_slide.notes_text_frame.text = "【1:20-2:10 结果】最后用一张清晰原生表格收束核心对比与结论。"

    out_path = Path("demo_academic_deck.pptx")
    prs.save(str(out_path))
    print(f"Saved demo deck: {out_path.resolve()} ({out_path.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
