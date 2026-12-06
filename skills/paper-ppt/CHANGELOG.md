# CHANGELOG — paper-ppt

格式：新版本在上。每个版本记三件事：**改了什么 / 为什么改 / 怎么回滚**。
版本号规则与修改流程见 `SKILL.md` §10。

---

## v3.2 — 2026-12-03

**全面对齐用户实操期待：双语 Abstract（#FF0000 高亮）、4 点加粗小标题 Intro、two_col 双栏、双层汇报稿（口播+9pt 灰注）、几何碰撞/禁 P 值门禁及手改原位精修工具。**

### 改了什么
- **`scripts/ppt_chrome.py` & `scripts/build_from_template.py`**：
  - `render_abstract()` 改为「英文 16pt 加粗黑字在上 + 中文 16pt 常规黑字换行在下」，支持 `==红字==`（`#FF0000`）高亮及动态均分垂直间距；
  - `render_l1()` 支持无「核心问题」框时自动展开全高 4 点 `**加粗小标题：**正文` 版式；
  - 新增 `kind: "two_col"`（`render_two_col()`），支持「左 1–2 行小图（图注严守左栏宽）+ 右大竖图」临床/影像布局；
  - `render_l6()` 收紧组内要点间距使主次层次分明；全流程自动统一 `CXCR5⁺`/`CD8⁺`/`CD45⁻` 规范上标。
- **`scripts/build_script_docx.py`**：
  - `汇报稿·注` 升级为默认 `等线 9pt #595959` 段下缩进灰注样式，支持 `script.items` 第三元素直接生成对应 Fig. 下方答疑备忘；
  - 新增 `emit_rich_runs()` 解析 `^sup^` 原生上标（`Ly6C^high^`、`Cxcr5^-/-^`）与 `**加粗**` 重点词并自动统一 `⁺`/`⁻`。
- **`scripts/audit_deck.py` & `scripts/script_qc.py`**：
  - `audit_deck.py` 放行 `#FF0000` 机制高亮，新增全页形状**碰撞重叠检测**与**画布越界检测**（`--strict` 直接拦截）；
  - `script_qc.py` 允许块内 `汇报稿·注` 并强化块末结论句顺位检查，新增**禁空括号 `（）`**、**禁念 P 值检查**（`--no-pvals`）与附注字体一致性检查。
- **新增 Mode B 脚本 `scripts/sync_edited_deck.py` + `references/04_post_edit_polish.md`**：
  - 支持先备份至非桌面目录再原位刷新章节号、24pt 白字角标、12pt 页码、日期与 `⁺`/`⁻` 符号，同时诊断碰撞与 Word `（pN）` 对齐差异，绝不覆盖封面图、红框分组或演讲者备注。
- **文档同步升级**：更新 `SKILL.md`、`references/02_template_and_script.md` 默认规则（必出 1–2 页双语 Abstract、`Discussion` 正文去 `（AI 拟稿）` 尾标、保留跨物种与关键 WB）。

### 为什么改
- 对照实测论文 17 页初版出品与手动精改后的 22 页版本，弥补 6 项体系级落差：补齐双语 Abstract 与红字机制高亮、优化 Intro 结构、解决单页挤版/误删关键验证及缺 `two_col`、实现汇报稿「口播主文 + 9pt 灰注」分层与真上标保留、在机械审计阶段拦住压字与越界、并固化手改后安全原位精修路线。

### 怎么回滚
- `python _meta/ver.py rollback 3.1`

---

## v3.1 — 2026-12-02

**封装默认「先精裁后分页」高质量闭环。**

### 改了什么
- **`scripts/extract_paper.py`**：新增 `--manifest <assets/manifest.json>` 参数，将已裁面板的精确 `panel_id`、`mode`、页码与 `aspect`（含 `>= 3.0` 的 L7 提示）直接注入 `llm_packet.md`，避免大模型盲猜面板名或把超宽图塞进窄槽。
- **`SKILL.md` & `references/03_low_cost_dispatch.md`**：将默认标准流程理顺为「① 探图精裁出 `manifest.json` → ② 带清单抽文并定 `deck_plan.json` → ③ 2 页母版追加建页 → ④ 机械质检 + 轻模型看单张 `deck_contact.png` 排雷」，并区分默认推荐的「AGY 内半自动模式」与长文「混搭模式」。

### 怎么回滚
- `python _meta/ver.py rollback 3.0`

---

## v3.0 — 2026-12-02

**彻底瘦身为轻量路由 + 2 页母版追加生成 + 混合 `srcRect` + 四层省额分工。**

### 改了什么
- **瘦身拆分**：将 943 行 `SKILL.md` 压缩为 ~65 行轻量路由入口，技术细则拆入 `references/01_crop_and_srcrect.md`、`02_template_and_script.md`、`03_low_cost_dispatch.md`；统一使用共用环境 `python`，移除全部 `<agent_config>` 硬编码。
- **2 页母版追加工作流**：新增 `scripts/make_clean_template.py`（从成品提炼 `组会文献汇报母版_2页.pptx`）、`scripts/ppt_chrome.py`、`scripts/build_from_template.py`，封面留空由用户补入，正文页在「空白」版式追加并自动同步 `-汇报稿.docx` 与 `英文标题对照表.md`。
- **0-Token 抽文与混合裁切**：新增 `scripts/extract_paper.py`（含剪贴板桥接打包）与 `scripts/crop_paper_figs.py`（`scout` 自动探图出网格图 + `export` 默认 `srcRect`、超窄竖条自动转独立图）。删除过时的 `scripts/build_skeleton.py`。
- **修复全部文档与质检脚本冲突**：
  - 统一图框为 `#5B9BD5` 1.0 pt 原生 `pic.line`，修复 `audit_deck.py` 读取 `LineFormat` 属性报错的 bug 并新增 `--strict`；
  - `whitelist_scan.py --allow-pics` 放行合法的子对象成组 `grpSp`；
  - `head_audit.py` 允许 `Abstract` 页型并自动跳过封面/封底；
  - `script_qc.py` 支持 `Extended Data Fig.`/`ED Fig.`、小写面板号、可选 `Introduction` 块、1–2 条结论句及 `--plan`；
  - `crop_qc.py` 默认 `--dpi 300` 并新增 `--manifest` 混合裁切质检。

### 怎么回滚
- `python _meta/ver.py rollback 2.0`

---

## v2.0 — 2026-10-28

**这是第一个真正可回滚的版本。** 更名 + 补齐 6 条实战经验 + 装上版本库。

### 更名

- `pdf-figures-to-deck` → **`paper-ppt`**（目录原地改名，旧名已写进 description 保留触发）。
- 为什么改：原名字只说「从 PDF 取图」，实际覆盖取图 → 排版 → 自检 → 汇报稿 → 演进，名不副实。
- 旧目录不留残壳（避免两个高度相似的技能互相抢触发）。

### 版本纪元重置

- 正文里散落的「v1.4 / v1.5 / v1.8 补」标记**全部失效**：那 8 轮改动没有任何一轮留过快照，
  声称「回滚到 v1.8」是做不到的。
- 因此把 `import-baseline`（更名前原样，tag `import-baseline`，commit `f1e368d`）作为
  **不可回滚的史前状态**保留，v2.0 起重新计版本。要回到更名前，用
  `ver.py rollback baseline`。

### 新增内容

| 编号 | 章节 | 经验 | 来源 |
|---|---|---|---|
| E-01 | §2.6 | 一张原图 + 多个 `srcRect` 切片，替代预裁多个 PNG | 用户 p6/p12 的实际做法（一张 `image6.png` 四个 `srcRect`） |
| E-02 | §5.6 | 图片蓝框用 `pic.line` 原生属性，不叠无填充矩形 | 我用 36 个矩形套图 → 错位、污染白名单、色值也错（`#5B9BD5` ≠ `#0070C0`） |
| E-03 | §5.7 | 图片尺寸按「要看清什么」分档，废掉 `<2.5″ 不上屏` 全局阈值 | 1c 只需辨颜色（1.42″）、1d 要读 11 个基因名（4.29″） |
| E-04 | §5.8 | 图注按「行」挂，不按「面板」挂 | 用户 1c+1d 一行一注、1e+1f 一行一注（4 面板 2 注 1 页） |
| E-05 | §5.9 | 图上中文标注与图打包成组 | 用户 p6 贴 recMac / CD206hi IMs / Pan，p9 贴解剖结构名 |
| E-06 | §7.9 | 封面七字段清单 + Abstract 1–2 页 | 用户版本有 2 页 Abstract（1825 字），我原来没有 |
| E-07 | §7.91 | 接手旧 deck 的四步规程：先抽 XML，禁止用数量差反推内容 | 我用「页数差 − 图数差」误判 4g 被删、1c 被删 |

另加：

- **§0.0 决策清单**（19 条一页表）—— 开工前先扫一遍，省掉来回。
- **§9 坑位表 +6 行** —— 对应 E-01/E-02/E-04/E-05/E-07。
- **§10 技能演进规程** —— 版本号规则、经验条目生命周期（生效/存疑/作废，作废不删）、
  修改流程（提案 → 点头 → 落盘 → 自检）。

### 新增装置

| 文件 | 作用 |
|---|---|
| `_meta/ver.py` | `list / status / save / rollback / diff`，回滚生成新 commit 而非改写历史 |
| `_meta/selfcheck.py` | 七项机械自检，防止「文档改了、脚本废了」 |
| `CHANGELOG.md` | 本文件 |
| `.gitignore` | 忽略 `__pycache__` 等 |
| `.git` | 版本库本体（仓库级身份 `Developer <dev@example.com>`，不动全局配置） |

### 怎么回滚

```bash
PY=python
$PY _meta/ver.py rollback baseline   # 回到更名前的原样
$PY _meta/ver.py rollback prev       # 回到上一个版本
```

### 未做（明确记下来，不是忘了）

- 存量一百多条经验**没有**回溯编号 —— 只在新经验上从 E-01 计。
- 模板规范与骨架 pptx 未复制进技能（只记路径，见 §10.6）。
- 上一版 deck 的三个小瑕疵（p9 红字压字、汇报稿两处双空格、`CXCL13三种` 缺空格）属交付物问题，
  不进技能。

---

## 史前（无版本号，不可逐版回滚）

`import-baseline`（commit `f1e368d`，2026-10-28）：从 `pdf-figures-to-deck` 原样接管，
仅改目录名，内容零改动。共 16 个文件、14 个脚本、2587 行。

再往前的 v1.0–v1.8 只有正文里的文字标记，**没有快照**，无法重建。
