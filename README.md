# paper-ppt-skill

[English](#english) | [简体中文](#简体中文)

---

<a id="english"></a>
## English

An AI agent skill and deterministic Python toolkit for turning scientific paper PDFs into **editable journal-club presentation decks (`.pptx`)** paired with **synchronized presenter speaker scripts (`.docx`)**.

### Key Capabilities

- **Zero-Token PDF Scouting & Hybrid Figure Cropping (`crop_paper_figs.py`)**: Detects figure panels from paper PDFs, generates labeled contact sheets, and exports either lossless `srcRect` region references or standalone crops for ultra-wide/tall panels (`aspect >= 3.0`).
- **2-Page Clean Master Append Workflow (`build_from_template.py`)**: Builds bilingual `Abstract` slides (supporting `#FF0000` mechanism highlights), structured `Introduction` bullet cards, `rows` / `two_col` / `l7` figure layouts, and three-column `Discussion` summaries without overwriting cover or back-cover branding.
- **Synchronized Presenter Script (`build_script_docx.py`)**: Generates a matching `<project>-汇报稿.docx` with native superscripts (`Ly6C^high^` -> superscript), inline `9pt` gray Q&A notes, and bolded per-slide takeaways.
- **Deterministic Quality Gates (`audit_deck.py`, `script_qc.py`, `whitelist_scan.py`)**: Checks shape collisions, canvas bounds overflow, empty parentheses, spoken p-value bans (`--no-pvals`), and structural consistency.
- **Safe Post-Edit Sync (`sync_edited_deck.py`)**: Refreshes section badges, page numbers, dates, and superscripts in place on manually edited decks while creating a mandatory non-Desktop backup first.

### Repository Layout

```text
paper-ppt-skill/
├── plugin.json                              # Antigravity plugin manifest
├── requirements.txt
├── LICENSE
└── skills/
    └── paper-ppt/
        ├── SKILL.md                         # Lightweight agent routing entrypoint
        ├── CHANGELOG.md
        ├── templates/
        │   └── journal_club_template_2p.pptx
        ├── references/                      # Crop, template, dispatch, and post-edit SOPs
        ├── scripts/                         # Deterministic Python build & QC scripts
        └── _meta/                           # selfcheck.py & local version utility
```

### Installation & Multi-Client Setup

1. **Install Python dependencies**:
   ```bash
   pip install -r requirements.txt
   ```
2. **Mount into your AI agent**:
   - **Antigravity**: Clone this repository into your plugins directory (uses `plugin.json` + `skills/paper-ppt/`).
   - **Claude Code / Codex / Open-Standard Agents**: Copy or symlink `skills/paper-ppt/` into your agent's `skills/` directory (e.g., `~/.claude/skills/paper-ppt`).
3. **Optional environment variables**:
   - `PAPER_PPT_AUTHOR`: Default presenter name written into Cover/Back slides and `.docx` metadata (defaults to `Presenter`).

### Quick Self-Check

```bash
python skills/paper-ppt/_meta/selfcheck.py
```

---

<a id="简体中文"></a>
## 简体中文

面向学术组会汇报场景的 AI Agent 技能与确定性 Python 工具链：将英文科研论文 PDF 转化为**可编辑双语组会汇报 `.pptx`**，并同步生成**逐页对齐的口播讲稿 `.docx`**。

### 核心特性

- **零 Token 探图与混合无损裁切（`crop_paper_figs.py`）**：自动识别论文图表生成预览网格图，常规面板走 `srcRect` 无损切片，超宽/超窄长条（`aspect >= 3.0`）自动导出独立高清图。
- **2 页纯净母版追加生成（`build_from_template.py`）**：内置可立即运行的 2 页纯净母版（`templates/journal_club_template_2p.pptx`），支持双语 `Abstract`（含 `#FF0000` 机制高亮）、4 点加粗小标题 `Introduction`、`rows` / `two_col` 双栏 / `l7` 布局与三栏 `Discussion` 总结。
- **双层口播汇报稿（`build_script_docx.py`）**：自动产出 `<项目名>-汇报稿.docx`，支持原生上标（如 `Ly6C^high^`）、`9pt` 灰字答疑备忘（`汇报稿·注`）与块末整段加粗结论句。
- **硬门禁质检（`audit_deck.py` / `script_qc.py` / `whitelist_scan.py`）**：自动拦截形状碰撞重叠、画布越界、空括号与口播念 P 值问题。
- **手改稿安全原位精修（`sync_edited_deck.py`）**：保留封面图、红框分组与备注，先备份至非桌面目录再刷新角标、页码与单价符号上标（`⁺`/`⁻`）。

### 安装与多客户端接入

1. **安装依赖**：
   ```bash
   pip install -r requirements.txt
   ```
2. **挂载至任意支持 `SKILL.md` 的客户端**：
   - **Antigravity**：整仓放入插件目录即可通过 `plugin.json` 自动识别。
   - **Claude Code / Codex / 其他 Agent**：将 `skills/paper-ppt/` 放入对应客户端的 `skills/` 目录即可触发。
3. **可选环境变量**：
   - `PAPER_PPT_AUTHOR`：设置封面/封底默认汇报人署名（未设置时默认为 `Presenter`）。

### 自检验证

```bash
python skills/paper-ppt/_meta/selfcheck.py
```

## License

[MIT License](./LICENSE)
