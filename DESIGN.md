# 设计规范（DESIGN.md）

> **版本**：表格宏 v1.0.9（Executive Slate-Navy / 沉稳商务深藏青工作台）  
> **实现**：[`macro/tools/build_console_base.py`](macro/tools/build_console_base.py)、[`macro/tools/add_console_shapes.ps1`](macro/tools/add_console_shapes.ps1) 与 [`macro/src/mUI.bas`](macro/src/mUI.bas)、[`macro/src/mExport.bas`](macro/src/mExport.bas)  
> 注：原 `v1.6.0` Qt `.exe` 桌面界面规范已随 `.exe` 版本一并停用归档。

## 1. 视觉方向

面向汽车线束工艺与车间核对场景的 Excel/WPS 原生表格工作台：商务深藏青（`#1E3A5F`）为主，搭配浅蓝灰、极简冷灰画布与白色卡片边界，信息层级克制清晰，保证在 WPS 与 Microsoft Excel 中零字体偏移、零 ActiveX 依赖。

## 2. 色彩与排版 Tokens

| 语义角色 | Hex 色值 | 用途 |
| --- | --- | --- |
| 画布底色 `CANVAS` | `#F4F6F9` | 操作台外部画布与输入框底色 |
| 卡片表面 `WHITE` | `#FFFFFF` | 01~05 功能卡片、次级按钮底色 |
| 次级条带 `ALT` | `#EEF2F6` | 状态摘要框、表格元数据键、表头筛选底 |
| 斑马条纹 `BAND` | `#F8FAFC` | MBOM 与辅助页隔行斑马纹 |
| 进度轨道 `TRACK` | `#E2E8F0` | 操作台单元格进度条底轨 |
| 商务主色 `PRIMARY` | `#1E3A5F` | 主行动按钮、结果页表头、分卡标题、初始看板强调边框 |
| 主色浅底 `SOFT` | `#EBF1F6` | 次强按钮底色、看板标签底色 |
| 主文文本 `TEXT` | `#1E293B` | 正文、键值、数据单元格 |
| 次级文本 `SECOND` | `#475569` | 说明、提示、已选路径状态 |
| 弱辅助文 `WEAK` | `#7C8B9E` | 占位符与角注 |
| 错误警示 `DANGER` | `#B91C1C` | 必填看板缺失/异常报错与需处理状态 |
| 分隔边框 `BORDER` / `STRONG` | `#DDE3EA` / `#CBD5E1` | 卡片描边、表单网格框线 |

- 字体：`Microsoft YaHei`（操作台 9~20pt；MBOM 正文 10pt）。
- 按钮层级：全工作簿采用原生圆角矩形 Shape（无 ActiveX）：主行动按钮（实心 `#1E3A5F` 白字）→ 高亮次行动（浅蓝灰 `#EBF1F6` + 深藏青描边）→ 常规描边白底按钮。
