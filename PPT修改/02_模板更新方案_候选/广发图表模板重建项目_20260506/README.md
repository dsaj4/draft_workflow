# 广发图表模板重建项目

这个项目用于从零生成接近广发证券研究 PPT 风格的财务图表页。它不是继续修改原 PPT 图表缓存，而是把模板规律抽成配置，用 PptxGenJS 绘制可编辑的 PPT 形状图表。

## 快速复现

```powershell
npm.cmd install
npm.cmd run build
npm.cmd run render
```

生成结果：

- `outputs/gf_template_rebuild_test.pptx`
- `outputs/rendered/slide01.png` 至 `slide04.png`
- `outputs/gf_template_rebuild_montage.png`
- `outputs/reference_vs_rebuild_comparison.png`

## 主要文件

- `src/gf-style.js`：广发模板色号、字体、页面布局、图题栏、页脚等规则。
- `src/chart-primitives.js`：可复用图表绘制函数，包括柱线组合图、堆叠柱线图、折线图。
- `src/data-2026q1.js`：本次 1.3 财务分析测试数据。
- `src/build-test-deck.js`：生成测试 PPT 的入口。
- `docs/style-guide.md`：模板规律总结和验收说明。
- `assets/gf_logo_crop.png`：从验证版截图裁切的 logo 资产。
- `reference/`：上一轮已验证更新版 PPT 的第 19-22 页截图，用于样式对照。

## 设计取舍

本项目优先满足“样式一致、可批量复用”。图表由 PPT 形状重建，柱、线、轴、图例和文本均可在 PowerPoint 中编辑；但它不是 PowerPoint 原生 Chart 对象，因此不会带内置 Excel 数据表。若后续需要“原生图表 + 可刷新数据表”，建议在本项目规则稳定后再做第二条 OOXML chart-template 分支。

## 验收口径

本次用第 19-22 页财务分析数据做测试，已通过 PowerPoint COM 打开并导出截图。验收重点：

- 标题蓝、左侧红色标识、logo、页脚位置接近原模板。
- 图题栏为浅灰底、居中加粗黑字。
- 主色系为蓝 `#196BA5`、黄 `#E4C864`、灰 `#B6B6B6`。
- 柱线图、堆叠柱线图、折线图整体视觉风格与参考页一致。
