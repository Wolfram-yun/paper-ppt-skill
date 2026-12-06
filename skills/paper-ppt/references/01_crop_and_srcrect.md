# 01 · 图表无损裁切与混合 `srcRect` 手册

## 1. 两类图的不同定界方向（核心规则）

| 图类型 | 特征 | 定界算法 | 导出格式 |
|---|---|---|---|
| **主图（矢量+位图混合）** | `get_drawings()` 达数十至数千条；绝不能只抽嵌入图片（会丢坐标轴） | 在粗框内找非白墨迹包围盒 + `2 pt` 安全边距（`type: "main"`） | PNG（长边 ≤ 2400 px）；纯显微照片设 `photo: true` 走 JPEG q90 |
| **Extended Data / 附图** | 整页仅 1–3 张巨型栅格位图，坐标轴与面板字母已栅格化 | 先用 `ink_bands.py` + `ruler.py` 找白沟槽定粗框，再做 `ink_bbox ± 2 pt` **外扩**并限制在粗框内（`type: "ed"`） | JPEG q90（长边 ≤ 2600 px） |

> 常见报错对照：主图是「把外侧多余白边收掉」，ED 粗框本身就在白沟槽中间，若照主图再往里收，切线会压在墨迹上，导致 `crop_qc.py` 报切错线。

---

## 2. 混合输出原则（`srcRect` 优先）

`scripts/crop_paper_figs.py export` 默认按混合策略生成 `assets/manifest.json`：

- **默认走 `mode: "srcrect"`**：每幅图只保存一张高分整图 `assets/sheets/figN_sheet.*`，面板以 `[crop_left, crop_top, crop_right, crop_bottom]`（0–1 比例）记录进 `manifest.json`，建页时通过 PPT 原生 `srcRect` 裁剪显示。
  - **优点**：你在 PowerPoint 里点「图片格式 → 裁剪」就能随时把切偏的边拉回来；同一幅图内所有面板比例天然一致；PPT 体积大幅减小。
- **自动或手动走 `mode: "standalone"`**：
  - 宽高比 `< 0.35` 的超长窄竖条（自动触发，方便拆开或并排）；
  - 需要独立旋转、局部重排，或大图压缩需求时在 `crop_spec.json` 显式设 `"mode": "standalone"`。

---

## 3. `crop_spec.json` 格式与参数调优

由 `crop_paper_figs.py scout` 自动生成初稿，再对照 `qa/fig_scout_grid.png`（20pt 红色坐标网格拼图）微调：

```json
{
  "pdf": "D:/.../paper.pdf",
  "figures": [
    {
      "id": "fig1",
      "page": 3,
      "type": "main",
      "mode": "srcrect",
      "photo": false,
      "pad_pt": 2.0,
      "region": [40.0, 54.0, 562.0, 407.0],
      "panels": {
        "fig1-a": [42, 56, 216, 257],
        "fig1-b": [216, 56, 562, 257],
        "fig1-cd": [42, 257, 401, 345]
      }
    }
  ]
}
```

### 必须整组连写合并的两种情况
1. 两面板之间夹着**跨面板渐变标尺、共用颜色条或跨面板图例**；
2. 多张图紧贴堆叠、中间白沟槽墨迹无法分离（命名用连写字母如 `fig1-cd`）。

---

## 4. 裁切质控与辅助诊断工具

- **常规混合质检（推荐）**：
  `python scripts/crop_qc.py --manifest <work_dir>/assets/manifest.json`
- **传统 PDF 精确坐标质检（默认 `--dpi 300`，避免 200 dpi 亚像素误报）**：
  `python scripts/crop_qc.py boxes.json paper.pdf --dpi 300`
- **辅助定位脚本**：
  - `scripts/ink_bands.py <pdf> <page> <x0> <y0> <x1> <y1> --axis y|x`：扫描有墨内容带，定位行/列分割坐标。
  - `scripts/ruler.py <pdf> <page> <x0> <y0> <x1> <y1> out.png`：给任意局部区域叠加 20pt 坐标刻度。
  - `scripts/ascii_map.py`：无多模态或纯终端排查时输出 ASCII 密度图。
- **照片面板提示**：免疫荧光/H&E/病理显微图紧贴边界没有白边，边墨偏高属正常现象，看 `qa/crop_contact.png` 一眼确认即可。
