# Academic PPTX Skill (`academic-pptx-skill`)

[![License: MIT](https://img.shields.io/badge/License-MIT-7D1419.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-16448A.svg)](https://www.python.org/)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-SKILL.md-2B6CB0.svg)](skills/blue-white-academic-pptx/SKILL.md)

一套面向 AI Coding Agent（Antigravity / Claude Code / Cursor / Codex）的可编辑中文 PPTX 生成 Skill，内置**蓝色风**与**红色风**两套常用样式，**能够应对绝大多数课堂汇报、课程答辩与项目展示场景**。

---

## 绘制流程

1. **页面结构与汇报逻辑规划**  
   根据汇报主题梳理「背景目标 → 问题挑战 → 数据方法 → 实验结果 → 总结展望」的递进结构，使每页重点明确、衔接自然，并同步生成逐页演讲备注。
2. **AI 视觉出稿（预留真图空位）与素材裁剪**  
   按所选风格生成视觉参考稿，并在数据图表区域显式**留出纯白空位以承接真实实验图**（杜绝 AI 编造假图表）；经图生图去除文字后，透明裁剪封面主视觉、矢量图标与机制示意图等可复用小组件。
3. **统一母版复刻、原生组装与真图嵌入**  
   选定唯一视觉基准，基于 `python-pptx` 构建全套统一的顶部导航、标题条、卡片与页码框架，将裁剪素材、原生可编辑文字与原生表格组装进页面，并在预留空位中按原始比例精准嵌入真实高分辨率实验图，避免逐页样式不一致。
4. **实机渲染与逐页目检**  
   通过 PowerPoint / WPS 导出全页预览图并逐页核验排版与图文对齐，修整细节后输出最终可自由编辑的演示文稿。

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
│       ├── ppt_kit.py                       # 蓝色风原生组件库
│       └── widget_kit.py                    # 素材裁剪与图表适配工具库
└── examples/
    ├── quickstart_demo.py                   # 3 页示例生成脚本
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
