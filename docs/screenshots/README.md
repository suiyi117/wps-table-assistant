# 界面截图对比（虚构数据）

本目录保存 2026-12-18 体验优化前后的无头 Chrome 截图，全部使用页面内置虚构示例，不包含真实名单或工作区数据。

- `before/`：改动前的基线截图。
- `after/`：改动后的截图，覆盖工作台、侧栏、名称标准化、跨表匹配、表格汇总、数据清洗、双向核对和报名全流程，并包含 280 / 360 / 460 / 600 / 700 / 760 像素窄宽度检查。
- 截图使用本地静态服务与无头 Chrome 生成，仅作为浏览器视觉回归参考；WPS 宿主侧栏实际宽度与字体渲染仍需实机复核。

| 页面 | 改动前 | 改动后 |
| --- | --- | --- |
| 工作台 | `before/panel_420.png`、`before/panel_360.png` | `after/panel_420.png`、`after/panel_360.png`、`after/panel_280.png` |
| 名称标准化侧栏 | `before/dock_names_460.png` | `after/dock_names_460.png`、`after/dock_review_460.png`、`after/dock_names_280.png` |
| 名称标准化页面 | `before/names_work.png` | `after/names_work_1080.png`、`after/names_picker_1080.png`、`after/names_extract_1080.png`、`after/names_result_1080.png` |
| 跨表匹配 | `before/match_1080.png` | `after/match_demo_1080.png`、`after/match_candidates_1080.png`、`after/match_600.png` |
| 表格汇总 | `before/merge_1120.png` | `after/merge_demo_1120.png`、`after/merge_760.png` |
| 数据清洗 | `before/clean_1100.png` | `after/clean_demo_1100.png`、`after/clean_result_1100.png` |
| 双向核对 | `before/reconcile_1120.png` | `after/reconcile_demo_1120.png`、`after/reconcile_result_1120.png`、`after/reconcile_760.png` |
| 报名全流程 | `before/workflow_1160.png` | `after/workflow_demo_1160.png`、`after/workflow_700.png` |
