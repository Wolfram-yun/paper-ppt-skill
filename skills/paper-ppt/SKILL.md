---
name: paper-ppt
version: 3.2
description: 做组会文献汇报 PPT（可编辑 .pptx）及配套中文汇报讲稿（.docx）时使用。基于 2 页纯净母版追加成稿、封面留空、先精裁出 manifest 再分页、主图/ED 混合 srcRect 无损裁切、双语 Abstract（#FF0000 机制高亮）、4 点加粗小标题 Intro、two_col 左文右临床竖图、口播主文+9pt 灰字答疑备忘、碰撞/越界/禁 P 值门禁，以及手改稿原位精修同步。
agent_created: true
summary: 论文 PDF → 探图精裁 manifest.json → 带清单分页定 deck_plan.json（默认含双语 Abstract、4 点 Intro、two_col、去尾标 Discussion、口播+9pt 灰注汇报稿）→ 2 页母版追加建页 → 碰撞/P 值机械自检与单拼图排雷；另支持用户手改后原位同步。
read_when:
  - 需要把论文 PDF 做成组会文献汇报 PPT 和配套中文汇报稿 .docx
  - 需要对用户手改扩页后的组会汇报 PPT 和汇报稿做原位编号、对齐、符号统一与同步精修
  - 需要从论文 PDF 无损裁切主图或 Extended Data 图表（含 srcRect 裁剪）
  - 需要对文献汇报 PPT 或汇报稿做格式/页眉/碰撞/禁念 P 值/白名单/裁切质检
---

# `paper-ppt` · 组会文献汇报工作流（v3.2）

> 统一运行环境：`PY="python"`。
> 唯一基座母版：`templates/journal_club_template_2p.pptx`（桌面原件只读不改）。

## 1. v3.2 核心铁律与默认体例

1. **只追加、不重画，封面留空**：复制 2 页母版（封面+封底），「空白」版式插在中间；封面仅刷新 `汇报人：` 与 `汇报时间：`，论文信息由你填。
2. **默认生成 1–2 页双语 `Abstract`**：英文 **16pt 加粗黑字**在上、中文 **16pt 常规黑字**换行在下，支持 `==关键机制==` 标为 `#FF0000` 红色高亮（仅当你明确说「不要 Abstract」时跳过）。
3. **4 点式 `Introduction` 与去尾标 `Discussion`**：`Introduction` 默认写 4 条 `**加粗小标题：**正文`（痛点 → 双刃剑 → 突破口 → 本研究发现），不另挂底部「核心问题」框；`Discussion` 结尾三栏页（`l6`）正文**不挂** `（AI 拟稿）` 尾标（改记入演讲者备注）。
4. **放宽页数保清晰 + `two_col` 临床竖图**：荧光图、热图与临床影像优先放单行大图；跨物种验证与关键 WB 默认保留不删；临床 CT + 多组小图优先走 `kind: "two_col"`（左两排小图严守左栏宽 + 右大竖图）。
5. **双层汇报稿 + 零 P 值 + 统一 `⁺`/`⁻`**：口播主文不念琐碎 P 值与逐柱小数字；每个 `Fig.` 后可附 1 条 `9pt` 灰色 `等线` 答疑备忘（技术口径、marker、补充图提醒）；支持 `^上标^`（`Ly6C^high^`、`Cxcr5^-/-^`）与 `**加粗**`；PPT 与 Word 统一使用 `CXCR5⁺`、`CD8⁺`、`CD45⁻` 规范上标。
6. **图片精裁与安全门禁**：`pic.line` 设 `#5B9BD5` 1.0 pt 原生边框；主图/ED 混合 `srcRect` 裁切；严禁跳过重叠与出界碰撞质检。

---

## 2. 模式 A · 新建文献汇报四步闭环（先精裁后分页）

| 步骤 | 执行命令（均接在 `$PY` 后） | 产出与要点 | 细节按需读取 |
|---|---|---|---|
| **① 探图与精裁** | `scripts/crop_paper_figs.py scout <paper.pdf> --outdir <dir>`<br>精调 `crop_spec.json` 后：`scripts/crop_paper_figs.py export <paper.pdf> <crop_spec.json> --outdir <dir>`<br>`scripts/crop_qc.py --manifest <dir>/assets/manifest.json` | `assets/manifest.json`（精确 `panel_id` 与宽高比）<br>`qa/crop_contact.png`（轻模型看 1 张图确认不切轴） | [01_crop_and_srcrect.md](references/01_crop_and_srcrect.md) |
| **② 抽文与分页** | `scripts/extract_paper.py <paper.pdf> --outdir <dir> --manifest <dir>/assets/manifest.json [--copy-clipboard]` | `paper_extract.json`、`llm_packet.md` → 定 `deck_plan.json` | [03_low_cost_dispatch.md](references/03_low_cost_dispatch.md) |
| **③ 母版追加出稿** | `scripts/build_from_template.py <deck_plan.json> --manifest <dir>/assets/manifest.json` | `<project>.pptx`、`<project>-汇报稿.docx`、`英文标题对照表.md` | [02_template_and_script.md](references/02_template_and_script.md) |
| **④ 质检与单图排雷** | `scripts/audit_deck.py <deck.pptx> --strict`<br>`scripts/head_audit.py <deck.pptx>`<br>`scripts/whitelist_scan.py <deck.pptx> --source <2页母版> --allow-pics`<br>`scripts/script_qc.py <汇报稿.docx> --plan <deck_plan.json> --no-pvals`<br>`scripts/export_check.py <deck.pptx> <dir>/qa/slides_png`<br>`scripts/make_contact_sheet.py <dir>/qa/slides_png <dir>/qa/deck_contact.png 3` | 五色（含 `#FF0000`）+ 碰撞 + 越界 + 禁 P 值机械自检 + **1 张** `qa/deck_contact.png` 目检 | [03_low_cost_dispatch.md](references/03_low_cost_dispatch.md) |

---

## 3. 模式 B · 用户手改稿原位精修同步（保封面/分组/高亮）

- 当你已经在 PPT/Word 中手动扩页、添了封面文章截图、做了 `GROUP` 红框或手写备注后：先 dry-run 诊断，再备份至非桌面目录后 `--write` 原位精修（保留所有手工元素，严禁从头覆盖）：
  `$PY scripts/sync_edited_deck.py <deck.pptx> --docx <汇报稿.docx> --backup-dir <非桌面备份目录> [--date YYYY/MM/DD] [--write]`
- 操作规程、OOXML `GROUP` 外框等比缩放铁律及 Word 上标/加粗保护详见：[04_post_edit_polish.md](references/04_post_edit_polish.md)。

---

## 4. 辅助工具与技能维护

- **辅助定位**：`scripts/ink_bands.py`（墨迹扫描）、`scripts/ruler.py`（20pt 坐标刻度）、`scripts/ascii_map.py`（密度图）。
- **独立讲稿工具**：`scripts/build_script_docx.py`、`scripts/build_script_skeleton.py`、`scripts/render_docx.py`（`--outdir` 传绝对路径）。
- **版本维护**：改完后 `$PY _meta/ver.py save "说明"` → `$PY _meta/selfcheck.py` 全绿 → 运行 `sync_plugin.ps1`。
