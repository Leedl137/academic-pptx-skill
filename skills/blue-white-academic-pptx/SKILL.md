---
name: blue-white-academic-pptx
description: Use when creating 100% natively editable Chinese academic, course defense, or technical R&D PowerPoint (.pptx) decks in blue-and-white or burgundy-and-white academic card styles with Microsoft YaHei (>=14pt) typography, unified vector chrome, cropped AI visual widgets, structured native tables, embedded 300-DPI charts, and speaker-perspective narrative logic.
---

# Academic Native Editable PPTX (Unified Component + Speaker Logic)

## Overview
Build 100% natively editable Chinese academic defense and R&D PowerPoint (`.pptx`) decks in **Blue-and-White (`#16448A`)** or **Burgundy-and-White (`#7D1419`)** institutional styles using `python-pptx` + `ppt_kit.py` + `widget_kit.py`. Every single text box, header ribbon, navigation bar, table, and chart is natively editable in PowerPoint and WPS, with `微软雅黑` forced across all Latin (`a:latin`), East Asian (`a:ea`), and complex-script (`a:cs`) XML nodes.

## Core Golden Rules (Non-Negotiable)

1. **Never Paste Per-Page AI Full Backgrounds onto Inner Slides (Zero Style Drift)**
   - Generating 14 independent AI slide backgrounds inevitably produces inconsistent title ribbons, nav bar spacing, card header heights, and borders across pages.
   - **Correct Flagship Workflow (Hybrid Component Replication)**:
     1. Use AI image generation (e.g., `gpt-image-2.6-all`, `1536×1024`) to explore visual direction and harvest high-craft bespoke artwork (cover illustration, minimalist icons, vector mechanism diagrams).
     2. Run Img2Img text erasure (`/v1/images/edits`) to obtain text-free artwork cleanly.
     3. **Baseline Alignment Gate**: If AI-generated slides show multiple candidate title-ribbon or card styles (e.g., slanted `//` ribbon vs. plain text vs. chevron bar), **present the variants and ask the user to pick ONE canonical baseline style** (or lock to the user's reference template) before full assembly.
     4. **Crop & Reuse AI Widgets (`widget_kit.py`)**: Crop individual icons to transparent RGBA and mechanism diagrams tightly, then rebuild ALL inner slides (`P02–PN`) on a **100% pixel-identical native vector master** (identical top progress nav bar, identical section title ribbon `y` & shape, identical card header height & border, identical bottom trim & page corner).
     5. Keep the clean text-free AI hero artwork ONLY for the **Cover slide** (`P01`).

2. **Hard Minimum Font Size `≥ 14 pt` (Classroom Projection Standard)**
   - **HARD ASSERT**: Every single text run on every slide — body copy, table cells, footers, nav tabs, and diagram box labels — MUST be **`≥ 14.0 pt` `微软雅黑`**. Never use `9–12 pt` micro-text that leaves cards half-empty.
   - Text should comfortably fill **~80–90%** of its containing card/cell with balanced line spacing (`1.20–1.30`) and **zero single-character orphan wraps**.
   - Recommended scale on `13.5 × 9.0 in` (`3:2`) or `13.333 × 7.5 in` (`16:9`) canvas:
     - Cover main title: `38–42 pt` bold; Cover presenter/meta: `18–19 pt`;
     - Inner slide title ribbon: `20–22 pt` bold;
     - Card headers: `16–18 pt` bold; Top nav & page counter: `14.5 pt` bold;
     - Card body prose & native table cells: `14.0–15.5 pt`.

3. **Clean, Dignified Cover Slide (No Cluttered KPI Boxes)**
   - Unless the user explicitly requests cover KPIs, keep Slide 01 strictly clean and authoritative: **Course/Event Pill + Main Title + Subtitle + Editable Presenter / Course / Date block + Bottom Context Bar**.
   - **Never copy any university name or crest** from reference templates — always replace with the user's project badge/name.

4. **Speaker-Perspective Narrative Logic (讲解人视角 起—承—转—合)**
   - Design every slide from the **presenter standing on stage**, NOT as a database dump:
     - **Slide 02 (`研究背景`)**: NEVER open with dry dataset statistics or raw metrics! Open with **real-world pain points** anyone in the room immediately understands (why it hurts, why existing approaches fail), then introduce the dataset and progressive goals.
     - **Slide 03 (`核心挑战`)**: Bridge business pain points into **why a naive model fails** (3–4 concrete technical/modeling bottlenecks).
     - **Data & Feature Slides (`P04–P05`)**: Explain **what physical reality each feature group captures** in plain Chinese (never dump raw column names like `cur / lag1-2` or `model_mean_exec_te`), and include a roadmap preview of the modeling stages ahead.
     - **Method Slides (`P06–P09`)**: Each slide answers ONE clear speaker question (*"What did baseline models reveal?"*, *"Why did ensembles beat single trees and what drove the predictions?"*, *"What did unsupervised learning uncover without labels?"*).
     - **Result & Reflection Slides (`P10–P13`)**: Present side-by-side test tables + curves, include an **honest error/failure-mode reflection** (professors love critical analysis!), and give a **dialectical conclusion** on ensembling/fusion rather than claiming blind stacking always wins.
     - **Closing Slide (`P14`)**: Loop directly back to Slide 02's opening pain points with an actionable deployment/engineering loop + outlook.
   - Attach **timed Simplified Chinese speaker notes** (`【0:35-1:15 ...】`) to every single slide matching the exact narrative flow.

## Two Institutional Color Palettes

| Role | Blue-White R&D (`#16448A`) | Burgundy-White Defense (`#7D1419`) |
|---|---|---|
| Primary Header / Ribbon / Active Tab | `#16448A` (`NAVY`) | `#7D1419` (`BURG`) |
| Deep Emphasis / Dark Title | `#0D2F66` (`NAVY_DARK`) | `#630E12` (`BURG_DARK`) |
| Secondary Accent (`//` Stripe) | `#2B6CB0` (`STEEL`) | `#B35459` (`BURG_LIGHT`) |
| Insight Card Body Tint | `#F5F9FE` (`ICE_LIGHT`) | `#FBF5F5` (`BLUSH`) |
| Table Highlight Row | `#EDF4FC` (`ICE_BG`) | `#F9E4E6` (`BLUSH_HI`) |
| Hairline Card/Table Border | `#BFD4F2` | `#D8C4C4` |
| Body Text / Muted Text | `#1E293B` / `#475569` | `#222226` / `#4E4E56` |

## Real-Data Figure & Chart Integration Rules
- **Auto-trim excess outer white margins** (`10 px` clean padding) before embedding so every 300-DPI figure fills its card container maximally while keeping 100% exact aspect ratio (never stretch).
- **Smart Aspect-Ratio Restacking (`widget_kit.trim_and_fit_figure`)**: When a wide `1×2` subplot figure (e.g., side-by-side ROC & PR curves) is placed inside a tall right-side card slot, split it cleanly along the **widest contiguous pure-white vertical gap near `0.44W–0.56W`** (avoiding clipping the right subplot's y-axis label!) and stack it vertically (`2×1`) for ~1.8× larger readability.
- Keep all real charts as independent, selectable PPTX picture shapes inside clean white native card frames.

## Bundled Helpers
Located in `skills/blue-white-academic-pptx/`:
- `ppt_kit.py`: Blue-White 16:9 native card/table/header/footer builder (`13.333 × 7.5 in`).
- `widget_kit.py`: Universal helpers for **both** Blue-White and Burgundy-White unified decks:
  - `set_yahei(run, size_pt, ...)` with hard `MIN_FONT_PT = 14.0` guard;
  - `crop_icon_to_rgba(img, box)` and `crop_white_icon_on_dark(img, box)` for lossless transparent AI widget extraction;
  - `crop_tight_panel(img, box)` for AI mechanism diagrams;
  - `prepare_figure_bytes(fig_path, vertical_restack=False)` with widest-gap clean `1×2 → 2×1` vertical restacking.

## Mandatory Visual QA Gate (PowerPoint COM Render)
Before delivering ANY `.pptx`:
1. Export all slides to PNG using real Microsoft PowerPoint COM (`$pres.SaveAs($outDir, 18)` — never rely on guesswork).
2. Stitch 2-column contact sheets (`qa_part1.png`, `qa_part2.png`) and inspect **EVERY SINGLE SLIDE** via `read_file`.
3. Verify ALL 6 checklist items:
   - [ ] 100% identical top nav, title ribbon position/style, card header height, and footer across all inner slides;
   - [ ] Zero text `< 14 pt`, comfortable 80–90% box fill, zero text overflow or clipping;
   - [ ] Zero single-character orphan wraps (`）`, `。`, `归`, `池`, etc. dangling on a new line);
   - [ ] Zero leftover AI text ghosts or mismatched background seams around cropped widgets;
   - [ ] Zero clipped chart axis labels and zero aspect-ratio distortion;
   - [ ] Zero university names/crests leaked from reference templates.
