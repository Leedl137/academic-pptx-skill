# Academic PPTX Skill (`academic-pptx-skill`)

[![License: MIT](https://img.shields.io/badge/License-MIT-7D1419.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-16448A.svg)](https://www.python.org/)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-SKILL.md-2B6CB0.svg)](skills/blue-white-academic-pptx/SKILL.md)

一套面向 AI Coding Agent（Antigravity / Claude Code / Cursor / Codex）的可编辑中文 PPTX 生成 Skill，**能够应对绝大多数课堂汇报、课程答辩与项目展示场景**。

---

## 核心能力

- **两套常用风格**：内置 **蓝白风格（`#16448A`）** 与 **红白风格（`#7D1419`）**，全套页面保持统一的顶部导航、标题条、卡片与页码样式。
- **全原生可编辑**：基于 `python-pptx` 构建，所有文字、表格与嵌入图表均可直接在 PowerPoint / WPS 中自由修改，默认统一使用 `微软雅黑` 且字号 `≥ 14 pt`，保证教室投影清晰易读。
- **兼容 AI 配图素材**：支持从 AI 生成的无字底图中裁剪透明图标与示意图，再嵌入统一矢量母版，避免逐页风格不一致。
- **贴合汇报逻辑**：按「背景目标 → 问题挑战 → 数据方法 → 实验结果 → 总结展望」组织页面，文字表述兼顾专业准确与通顺易懂，并附带逐页演讲备注。

---

## 目录结构

```text
academic-pptx-skill/
├── README.md
├── LICENSE                                  # MIT License
├── requirements.txt                         # python-pptx, Pillow, numpy, lxml
├── skills/
│   └── blue-white-academic-pptx/
│       ├── SKILL.md                         # Agent Skill 指令与规范
│       ├── ppt_kit.py                       # 蓝白风格原生组件库
│       └── widget_kit.py                    # 通用字体、图标裁剪与图表适配工具库
└── examples/
    ├── quickstart_demo.py                   # 3 页红白风格示例生成脚本
    └── crop_widgets_example.py              # 透明图标与图示裁剪示例
```

---

## 快速使用

### 1. 安装依赖

```bash
pip install -r requirements.txt
```

### 2. 安装为 Agent Skill

克隆仓库后，将 `skills/blue-white-academic-pptx` 复制到对应 Agent 的 Skills 目录即可：

```bash
git clone https://github.com/Leedl137/academic-pptx-skill.git

# 示例（Windows PowerShell / Antigravity）：
Copy-Item -Recurse academic-pptx-skill\skills\blue-white-academic-pptx "$HOME\.gemini\config\skills\"
```

- **Antigravity**: `~/.gemini/config/skills/blue-white-academic-pptx`
- **Claude Code / Cursor**: `~/.claude/skills/blue-white-academic-pptx` 或项目内 `.claude/skills/blue-white-academic-pptx`

### 3. 运行示例

```bash
python examples/quickstart_demo.py
```

运行后将在当前目录生成可直接在 PowerPoint / WPS 中编辑的 `demo_academic_deck.pptx`。

---

## 开源协议

本项目基于 [MIT License](LICENSE) 开源。
