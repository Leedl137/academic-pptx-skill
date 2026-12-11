---
name: blue-white-academic-pptx
description: Use when creating 100% natively editable Chinese classroom, course defense, or project presentation PowerPoint (.pptx) decks in blue-and-white or red-and-white card styles with Microsoft YaHei (>=14pt) typography, unified vector chrome, cropped AI visual widgets, native tables, and embedded 300-DPI charts.
---

# Academic Native Editable PPTX Skill

## Overview
Build 100% natively editable Chinese PowerPoint (`.pptx`) presentations for classroom reports, course defenses, and project presentations in **Blue-and-White (`#16448A`)** or **Red-and-White (`#7D1419`)** styles using `python-pptx` + `ppt_kit.py` + `widget_kit.py`. Every text box, header ribbon, navigation bar, table, and chart is natively editable in PowerPoint and WPS, with `微软雅黑` forced across all Latin (`a:latin`), East Asian (`a:ea`), and complex-script (`a:cs`) XML nodes.

## Core Rules

1. **Unified Vector Master + Cropped AI Widgets (Zero Cross-Page Style Drift)**
   - Never paste per-page AI full backgrounds onto inner slides, which causes inconsistent title ribbons, nav spacing, and card borders across pages.
   - **Recommended Hybrid Workflow**:
     1. Optionally use AI image generation (`1536×1024`) to harvest visual assets (cover artwork, minimalist icons, schematic diagrams), then run Img2Img text erasure (`/v1/images/edits`).
     2. **Baseline Confirmation**: If candidate pages exhibit multiple title-ribbon or card styles, let the user pick **one canonical baseline** and apply it uniformly to every inner slide.
     3. **Crop & Reuse (`widget_kit.py`)**: Crop clean RGBA icons and tight diagram panels, then build ALL inner slides (`P02–PN`) on a **100% pixel-identical native vector master** (consistent top nav bar, title ribbon, card header height, borders, and page corner).
     4. Keep clean text-free AI artwork for the **Cover slide** (`P01`) when desired.

2. **Hard Minimum Font Size `≥ 14 pt` (Projection Readability)**
   - Every text run across all slides — body text, table cells, footers, nav tabs, and diagram labels — MUST be **`≥ 14.0 pt` `微软雅黑`** (enforced via `widget_kit.set_yahei`).
   - Size text so it comfortably fills **~80–90%** of its containing card or cell with balanced line spacing (`1.20–1.30`) and zero single-character orphan wraps.
   - Typical scale (`13.5 × 9.0 in` or `13.333 × 7.5 in`): Cover title `38–42 pt`, Cover meta `18–19 pt`, Slide title ribbon `20–22 pt`, Card headers `16–18 pt`, Top nav & page number `14.5 pt`, Card body & table cells `14.0–15.5 pt`.

3. **Clean Cover Slide**
   - Keep Slide 01 clean and restrained unless the user requests extra widgets: **Course/Event Pill + Main Title + Subtitle + Editable Presenter / Course / Date block + Bottom Bar**.
   - Never copy university names or crests from reference templates — replace with the project name.

4. **Balanced Presentation Narrative (清晰专业、适度精炼)**
   - Organize the deck logically from the presenter's perspective (**背景目标 → 问题挑战 → 数据与方法 → 实验结果 → 总结展望**):
     - **Background (`P02`)**: Open with clear domain motivation and concrete project objectives before diving into technical metrics.
     - **Expression Tone**: Keep prose **clear, fluent, and academically grounded** — avoid raw code-field concatenation or overly dense jargon dumps, while also avoiding overly colloquial phrasing; polish key sentences so they read smoothly and professionally during delivery.
     - **Results & Reflection**: Combine native tables with real 300-DPI charts, include concise error/limitation analysis, and give objective conclusions on model/fusion trade-offs.
     - **Speaker Notes**: Attach timed Chinese speaker notes on every slide aligned with the slide flow.

## Two Built-in Color Themes

| Role | 蓝色风 (`#16448A`) | 红色风 (`#7D1419`) |
|---|---|---|
| Primary Header / Ribbon / Active Tab | `#16448A` | `#7D1419` |
| Deep Emphasis / Dark Title | `#0D2F66` | `#630E12` |
| Secondary Accent Stripe | `#2B6CB0` | `#B35459` |
| Insight Card Body Tint | `#F5F9FE` | `#FBF5F5` |
| Table Highlight Row | `#EDF4FC` | `#F9E4E6` |
| Hairline Card/Table Border | `#BFD4F2` | `#D8C4C4` |
| Body Text / Muted Text | `#1E293B` / `#475569` | `#222226` / `#4E4E56` |

## Chart Integration & Visual QA Gate
- Auto-trim outer white margins of 300-DPI figures while preserving exact aspect ratio (never stretch). When placing wide `1×2` dual-panel plots into tall right-side slots, use `widget_kit.prepare_figure_bytes(..., vertical_restack=True)` to split along the widest pure-white center gap and stack cleanly `2×1`.
- Before delivery, export all slides to PNG via PowerPoint COM (`$pres.SaveAs($outDir, 18)`), inspect contact sheets of every slide via `read_file`, and confirm:
  - [ ] Pixel-identical top nav, title ribbon, card chrome, and footer across all inner slides;
  - [ ] All text `≥ 14 pt`, zero overflow, zero single-character orphan wraps;
  - [ ] Clean widget edges, unclipped chart axes, and zero leaked template school names.

## Bundled Helpers (`skills/blue-white-academic-pptx/`)
- `ppt_kit.py`: Blue-and-white 16:9 native card/table/header/footer toolkit.
- `widget_kit.py`: Universal `≥ 14 pt` `微软雅黑` helper, transparent RGBA icon cropping, tight diagram cropping, and smart `1×2 → 2×1` figure restacking.
