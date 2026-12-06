# 02 · 2 页母版追加规范与同步汇报稿契约（v3.2）

## 1. 母版基座与「只追加、不重画」铁律

- **唯一基座母版**：`templates/journal_club_template_2p.pptx`（含第 1 页封面、第 2 页封底；桌面原件只读不改）。
- **生成逻辑**：`scripts/build_from_template.py` 复制 2 页母版，在「空白」版式追加正文页，最后把封底移回末尾并同步全部 `slidenum` 页码。
- **封面与封底约定**：封面正文区留空，仅刷新 `汇报人：` 与 `汇报时间：`；封底保留「敬请各位老师批评指正！」与底部信息条。

---

## 2. 正文版式、富文本与视觉规范

- **五色 Token**：主色 `#0C4994`、辅色 `#5B9BD5`、纯白 `#FFFFFF`、纯黑 `#000000`、机制高亮红 `#FF0000`（`audit_deck.py` 已放行，优先用于 `Abstract` 核心分子/结论标红）。
- **字体与符号规范**：PPT 全稿统一 `微软雅黑`（同时写 `a:latin`、`a:ea`、`a:cs`）；PPT 与 Word 的单价表面标志统一标准化为 **`⁺` / `⁻`**（如 `CXCR5⁺`、`CD8⁺`、`CD45⁻`、`Ly6C⁺`，不改 `PD-L1`/`GM-CSF` 连字符）。
- **行内富文本语法**（`ppt_chrome.py` 与 `build_script_docx.py` 通用）：
  - `==红字==` → `#FF0000` 高亮（PPT 支持，可嵌套或用于 `Abstract`）；
  - `**加粗**` → 局部关键词/小标题加粗（PPT 与 Word 均支持）；
  - `^上标^` → 原生上标（如 `Ly6C^high^Ly6G^low^`、`Cxcr5^-/-^`）。
- **页眉两页型**（`head_audit.py` 自动验收）：
  - **章名页**（`Abstract` / `Introduction` / `Discussion`）：24pt Bold，左侧序号白字居中于母版蓝块，标题右缘到 `x=11.880` 画 1pt 主色横线。
  - **结果页**（逐字抄录论文 Results 英文小标题）：20pt Bold，固定宽 `11.5613"` 折 ≤2 行，**不画横线**。
- **默认生成 `Abstract` 页（`kind: "abstract"`）**：
  - 每次默认生成 **1–2 页**双语 `Abstract`（仅用户明确不要时跳过）。
  - 每条卡片严格为「英文 16pt **加粗**黑字在上 + 中文 16pt **常规**黑字换行在下」，自动按行高均分纵坐标并清出右下页码空间。
- **默认 4 点式 `Introduction`（`kind: "l1"`）**：
  - 默认省略底部独立「核心问题」框，展开主文本框至全高，用 4 条 `**加粗小标题：**正文` 串起「临床痛点 → 双刃剑机制 → 突破口 → 本研究发现」。
- **单行大图与左两排右竖图（`kind: "two_col"`）**：
  - 荧光共定位、热图与临床影像优先独占单行（`rows` 单行放宽、保清晰度）；人源跨物种保守性验证与关键 WB 面板默认保留不删。
  - 临床配对统计 + CT/组织免疫荧光场景优先用 `kind: "two_col"`：左侧放 1–2 行图槽，图注严格限宽在左栏内（超长自动切 `16pt` 防侵入右栏），右侧放高挑竖图。
- **去尾标 `Discussion` 三栏页（`kind: "l6"`）**：
  - 固定 `创新点` / `局限` / `我的展望`（小标题 20pt 主色加粗，正文 18pt 黑字），正文**禁止带** `（AI 拟稿）` 尾标（把出处标注放进 `note` 演讲者备注），组内要点间距小于组间蓝标题间距。
- **几何碰撞与越界红线**（`audit_deck.py --strict` 强制检查）：
  - 内容页严禁图片/组框与图注互压，严禁元素超出 `x ∈ [0.05", 13.28"]` 或 `bottom > 7.15"`。

---

## 3. `deck_plan.json` Schema（v3.2）

```json
{
  "project": "组会文献汇报-论文简称",
  "paper": "Full Paper Title (FirstAuthor et al., Journal Year)",
  "author": "Presenter",
  "report_date": "2026/12/03",
  "slides": [
    {
      "kind": "abstract",
      "serial": 1,
      "title": "Abstract",
      "pairs": [
        ["In this study, we observe ==CXCR5+ monocytes== are enriched upon IR.", "本研究发现放疗后肿瘤内富集了大量 ==CXCR5+ 单核细胞==。"]
      ]
    },
    {
      "kind": "l1",
      "serial": 2,
      "title": "Introduction",
      "items": [
        "**临床痛点与科学问题：**放疗抵抗导致的局部复发仍是主要难题……",
        "**放疗的双刃剑免疫效应：**辐射既激活 T 细胞，又诱发促肿瘤髓系应答……",
        "**靶向髓系细胞的突破口：**……",
        "**本研究的核心发现：**……"
      ],
      "note": ["【文案来源】由 Abstract 与 Introduction 提炼"]
    },
    {
      "kind": "rows",
      "serial": 3,
      "title": "Exact Results Subheading Copied from Paper",
      "rows": [{"imgs": ["fig1-a", "fig1-b"], "cap": "一句话概括本行面板共同结论"}],
      "note": ["【图槽出处】Fig. 1A–1B（p3）"],
      "script": {
        "theme": "本页一句话中文主题",
        "items": [
          ["Fig. 1A–1B", "口播主文不念 P 值，讲清模型、处理与生物趋势。", "定量口径含占髓系比例、占总细胞比例及每毫克肿瘤绝对数。"]
        ],
        "closing": "本页加粗总结句。"
      }
    },
    {
      "kind": "two_col",
      "serial": 8,
      "title": "Clinical Validation",
      "left_ratio": 0.58,
      "left_rows": [
        {"imgs": ["fig6-f"], "cap": "33 例放疗患者中仅 PD 者外周单核升高（配 CT）"},
        {"imgs": ["fig6-hi"], "cap": "放疗后直肠癌免疫荧光实见 CXCL13 与 CD14+CXCR5+ 浸润"}
      ],
      "right_img": "fig6-g",
      "note": ["【图槽出处】Fig. 6F–6I（p10）"]
    },
    {
      "kind": "l6",
      "serial": 9,
      "title": "Discussion",
      "innov": ["创新点 1", "创新点 2"],
      "limit": ["局限 1", "局限 2"],
      "outlook": ["展望 1", "展望 2"],
      "note": ["【文案来源】由 Discussion 提炼，结合临床/综述视角补充（含 AI 拟稿）"]
    }
  ]
}
```

---

## 4. 配套汇报稿 `.docx` 规范（双层口播 + 备忘）

- 与 PPTX 同目录同名：`<project>-汇报稿.docx`，块头 `（pN）` 与物理幻灯片一一对应（Abstract / Intro / 纯文字讨论页默认不强制占块，Result 与机制图页一页一块）。
- **样式真源**（`scripts/build_script_docx.py` 统一生成，全篇字体 `等线`）：
  - `汇报稿·块头`：Heading 2、16pt 加粗、段前 44pt；
  - `汇报稿·正文`：10.5pt、`Fig. X：` 字符样式加粗；支持 `^high^` 真上标与 `**重点词**` 加粗；
  - `汇报稿·注`：**9pt 灰色 `#595959`**、左缩进 `0.5cm`（段下技术口径、marker 含义、补充图未展示提醒或交叉页码互指，以 `注：` 领起）；
  - `汇报稿·结论句`：10.5pt 整段加粗，落于每块最末（在所有说明段与 `汇报稿·注` 之后）。
- **机械门禁**（`scripts/script_qc.py --plan deck_plan.json --no-pvals`）：校验块内 `汇报稿·注` 层级、禁空括号 `（）`、禁止口播念出琐碎 P 值、`汇报稿·注` 字体一致为 `等线`。
