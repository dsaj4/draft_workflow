# 底稿修改说明

## 当前底稿

当前路演底稿放在：

- `01_当前底稿/概伦电子路演底稿.xlsx`

该底稿已包含：

- P19-P22 财务分析页
- P47 客户拓展页
- 更新后截图参考页
- 可编辑Excel图表、右侧数据来源、来源截图

## 来源截图

整理后的来源截图放在：

- `03_来源截图整理/来源截图整理`

其中包括：

- 金融终端截图
- 季度报告截图
- 年度报告截图

## 生成脚本

脚本放在：

- `02_生成脚本/prepare_source_screenshots.py`
- `02_生成脚本/create_roadshow_draft_excel.py`

脚本路径已改为当前规范化工作区结构。复跑建议在项目根目录执行：

```powershell
python "底稿修改\02_生成脚本\prepare_source_screenshots.py"
python "底稿修改\02_生成脚本\create_roadshow_draft_excel.py"
```

注意：复跑会覆盖 `01_当前底稿/概伦电子路演底稿.xlsx`，如需保留当前版本，请先复制到 `历史版本`。
