# 03 · 四层省额调度手册（高质量 + 最小 AGY 消耗）

核心原则：**先精裁出真实面板清单（`manifest.json`），再带入清单生成 `deck_plan.json`；取文本、裁图、建页、质检全交给 0-Token Python；识图只看单张拼图并由轻模型执行。**

---

## 推荐默认路径：AGY 内半自动模式（质量最高，额度降 ~80%）

1. **探图与精裁（Layer 0 + 轻模型/外部代理）**
   - 跑 `crop_paper_figs.py scout <paper.pdf> --outdir <work_dir>` 生成 `crop_spec.json` 初稿与 `qa/fig_scout_grid.png`。
   - 由轻模型（Hydrogen / Flash）或 `agy-powertools_external` 看这 **1 张** `qa/fig_scout_grid.png`，对照 20pt 红网格坐标写好精确 `crop_spec.json`。
   - 跑 `crop_paper_figs.py export` 与 `crop_qc.py --manifest <work_dir>/assets/manifest.json`，轻模型看 **1 张** `qa/crop_contact.png` 确认无切伤坐标轴或图例。
2. **抽文与分页定稿（带精确 `manifest.json`）**
   - 跑 `extract_paper.py <paper.pdf> --outdir <work_dir> --manifest <work_dir>/assets/manifest.json`。
   - `llm_packet.md` 已注入真实 `panel_id` 与宽高比（`>= 3.0` 自动标 `推荐 L7`），主窗口或外部代理仅用 1 轮纯文本输出无幻觉的 `deck_plan.json`。
3. **2 页母版追加建页 + 4 项机械质检（Layer 0，0 Token）**
   - `build_from_template.py <deck_plan.json> --manifest <work_dir>/assets/manifest.json`
   - `audit_deck.py <deck.pptx> --strict`
   - `head_audit.py <deck.pptx>`
   - `whitelist_scan.py <deck.pptx> --source "templates/journal_club_template_2p.pptx" --allow-pics`
   - `script_qc.py <汇报稿.docx> --plan <deck_plan.json>`
4. **单拼图视觉排雷（Layer 3，轻模型）**
   - 跑 `export_check.py <deck.pptx> <work_dir>/qa/slides_png` + `make_contact_sheet.py <work_dir>/qa/slides_png <work_dir>/qa/deck_contact.png 3`。
   - 仅让轻模型（Hydrogen / Flash）或 `swarm` 工人查看 `qa/deck_contact.png` 这 **1 张**总览图，报出溢出、折行或拥挤页后定点微调。
   - **绝对禁区**：不要在主力高配模型窗口逐张 `read_file` 20 张高清幻灯片 PNG。

---

## 超长重磅论文备选：混搭模式（25+ 页长文再省长输出额度）

1. 先按上面第 1 步在 AGY 内完成精裁，拿到精确的 `<work_dir>/assets/manifest.json`。
2. 本地跑 `extract_paper.py <paper.pdf> --outdir <work_dir> --manifest <work_dir>/assets/manifest.json --copy-clipboard`。
3. 把剪贴板里的 `llm_packet.md` 粘贴给 **Gemini 网页端**生成 `deck_plan.json`（因已带入精确 `panel_id` 与宽高比，不会张冠李戴）。
4. 保存为 `<work_dir>/deck_plan.json`，回到本地跑第 3–4 步一键成稿、机械质检与单拼图排雷。

---

## 外部低成本编码代理委派（`agy-powertools_external` / Hermes / IDE Agent）

- 若已在 Powertools 配置好经济 Direct-API 或 Codex 代理，可用 `external_worker_run` 传入 `<work_dir>/paper_extract.json`、`<work_dir>/qa/fig_scout_grid.png` 与 `<work_dir>/assets/manifest.json`，由其完成 `crop_spec.json` 调参、`deck_plan.json` 组装及全部 5 项机械自检。
