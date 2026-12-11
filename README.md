# Academic Native Editable PPTX Skill (`academic-pptx-skill`)

[![License: MIT](https://img.shields.io/badge/License-MIT-7D1419.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-16448A.svg)](https://www.python.org/)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-SKILL.md-2B6CB0.svg)](skills/blue-white-academic-pptx/SKILL.md)

一套面向 AI Coding Agent（Antigravity / Claude Code / Cursor / Codex）的**学术答辩与技术研发 PPTX 生产级 Skill**。  
专为解决「AI 生成的 PPT 文字不可编辑、字号过小看不清、跨页标题样式漂移、内容像数据库字段堆砌」四大痛点而设计。

---

## 核心特性 (Key Highlights)

1. **AI 视觉采矿 + 透明裁剪 + 100% 统一原生矢量母版（彻底消除跨页漂移）**
   - 拒绝把每页各异的 AI 整页底图直接铺在内容页上。
   - 先用生图模型探索视觉风格、图生图擦除文字，再用 `widget_kit.py` 无损透明裁剪出高水准图标与机制示意图，**所有内页基于同一套像素级统一的原生矢量母版（顶部导航栏、双斜杠主标题条、等高卡片、底部页码角标）重绘**，兼顾 AI 美感与出版级工程一致性。
   - 若 AI 初稿存在多种标题条/卡片样式，先由用户选定单一基准再统一复刻。
2. **硬性最小字号 `≥ 14 pt` + 全量原生「微软雅黑」**
   - `widget_kit.set_yahei()` 内置 `assert size_pt >= 14.0` 硬断言，同时显式锁定 XML `a:latin` / `a:ea` / `a:cs` 三端为 `微软雅黑`，确保 PowerPoint 与 WPS 下绝不回退默认字体、教室投影清晰饱满。
3. **双套高规格学术配色体系**
   - **蓝白科研风 (`#16448A`)**：国家重点研发计划 / 工程答辩蓝白卡片风格（`ppt_kit.py`）。
   - **红白学术风 (`#7D1419`)**：高校学位答辩 / 课程汇报深酒红+暖白卡片风格（`widget_kit.py`）。
4. **讲解人视角「起—承—转—合」叙事框架**
   - 强制从听众能听懂的现实痛点与目标切入，杜绝第 2 页就堆砌冷冰冰的统计术语或生硬代码字段名；封面保持干净克制（仅标题、副标题与答辩人/课程/日期），每页配备同步演讲稿备注。
5. **300-DPI 实验真图智能裁边与 `1×2 → 2×1` 纵向重排**
   - `widget_kit.prepare_figure_bytes()` 自动裁剪图表多余白边，并支持将超宽 `1×2` 双联图（如 ROC + PR 曲线）沿最宽连续纯白中缝无损重排为 `2×1` 纵向大图（完整保护右侧子图纵轴标签），在纵向图框内清晰度提升近 1.8 倍。

---

## 工作流架构 (Workflow)

```text
参考风格 / 需求输入
   │
   ├─► [可选] AI 视觉探索 (1536×1024) ─► 图生图去字 (/v1/images/edits)
   │                                           │
   │                                           ▼
   │                             widget_kit.py 无损透明裁剪
   │                           (封面主视觉 + 矢量图标 + 机制图)
   │                                           │
   ▼                                           ▼
选定唯一母版基准 ──────────► 100% 像素级统一原生矢量母版 (python-pptx)
   │                         ├─ 强制微软雅黑 & 硬保底字号 ≥ 14 pt
   │                         ├─ 原生可编辑表格 & 讲解人视角文案
   │                         └─ 300-DPI 真图自动裁边 / 2×1 纵向重排
   ▼
PowerPoint / WPS 实机导出 PNG ─► 拼图逐页视觉质检 (零溢出 / 零孤字折行) ─► 交付终版 .pptx
```

---

## 目录结构 (Repository Structure)

```text
academic-pptx-skill/
├── README.md
├── LICENSE                                  # MIT License
├── requirements.txt                         # python-pptx, Pillow, numpy, lxml
├── skills/
│   └── blue-white-academic-pptx/
│       ├── SKILL.md                         # Agent Skill 核心指令与完整规范
│       ├── ppt_kit.py                       # 蓝白科研风 16:9 原生组件工具库
│       └── widget_kit.py                    # 通用 ≥14pt 字体、RGBA 图标裁剪与图表重排工具库
└── examples/
    ├── quickstart_demo.py                   # 一键生成 3 页全原生可编辑红白/蓝白示例 PPTX
    └── crop_widgets_example.py              # 从无字 AI 底板透明裁剪矢量图标与机制图示例
```

---

## 快速安装与使用 (Installation & Quick Start)

### 1. 安装 Python 依赖

```bash
pip install -r requirements.txt
```

### 2. 作为 Agent Skill 安装

将 `skills/blue-white-academic-pptx` 目录复制到你所用 AI Agent 的全局 Skills 目录即可自动生效：

- **Antigravity**: `~/.gemini/config/skills/blue-white-academic-pptx`
- **Claude Code / Cursor**: `~/.claude/skills/blue-white-academic-pptx` 或项目内 `.claude/skills/blue-white-academic-pptx`

```bash
git clone https://github.com/Leedl137/academic-pptx-skill.git
# 示例（Windows PowerShell）：
Copy-Item -Recurse academic-pptx-skill\skills\blue-white-academic-pptx "$HOME\.gemini\config\skills\"
```

### 3. 运行示例脚本体验效果

```bash
python examples/quickstart_demo.py
```

运行后将在当前目录生成全原生可编辑的 `demo_academic_deck.pptx`（强制 `微软雅黑`、`≥ 14 pt`、含原生表格与演讲备注）。

---

## 开源协议 (License)

本项目采用 [MIT License](LICENSE) 开源，欢迎 Star、Fork 与二次定制。
