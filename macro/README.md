# Loop Sheet-to-MBOM Conversion Project · 宏源码说明（v1.1.6）

> **重要声明（2026-12-20）**：自 `v1.0.9 / v1.6.9` 起，**已停止维护并移除 Windows `.exe` 桌面版**，项目现**仅保留与维护本纯 VBA 表格宏版本（`.xlsm`）**，原生兼容 WPS 表格与 Microsoft Excel，运行时不依赖 Python、exe、外部 JSON 或联网。

本目录保存「线表转 MBOM」表格宏的可维护 VBA 源码与自动构建工具；构建产出的 `.xlsm` 位于 `macro/dist/`（构建产物不入 git 源码历史，可在 [作者主页](https://dream.learnpro.com.cn/project-mbom)、Releases 下载，或按下方命令从源码一键重建）。

## 目录

| 路径 | 作用 |
| --- | --- |
| `src/mConfig.bas` | 自动生成的内置规则与模板（由 `gen_config_vba.py` 读取 `../config/*.json` 生成） |
| `src/mUtil.bas` | 字典、Unicode/数值安全文本化、正则、稳定比较与可选诊断日志 |
| `src/mRules.bas` | `core/rules.py` 的 VBA 版：分类、颜色、线径、配置权重、焊点规则 |
| `src/mReader.bas` | 只读打开源工作簿、`RD_PromptSheet` 多表选择、自适应表头/别名/配置列、批量合并单元格探测 |
| `src/mTransform.bas` | 构造 43+N 列；双绞大组、普通压接大组（含过桥）、屏蔽 `MC***` 多跳连通合并；按配置回路集合拆组；合压保留真实端子；`_src` 去重标记 |
| `src/mGround.bas` | 只认点位表的搭铁连通大组 |
| `src/mEbom.bas` | 支持 A 型（横向矩阵）与 B 型（纵向堆叠）双格式 EBOM；多表手动选表；补全导线客户号/客户号Jetty、端子/雨塞 Jetty 与过桥 `&` 全量工艺，并生成辅料独立行 |
| `src/mExtract.bas` | **矩阵MBOM转横版MBOM**（原「按配置展开提取」）：识别 `X`/`x`/`1`、`F` 列半截前缀联动拼接、排除 AR+ 非配置列、跳过分隔/空行、漏标辅料告警、【提取对账】与可选拆表 |
| `src/mUpdater.bas` | 在线版本检测与安全旁路下载（Gitee 首选 → GitHub 兜底，字节数与 `PK` 头双校验，失败回退 Release 页；仅手动触发） |
| `src/mPoints.bas` | 压接/搭铁点位读取与 3 页标准点位表模板导出 |
| `src/mCoding.bas` | W1/W2/W3 初始看板校验与十进制不溢出顺延、分级发码与过桥拓扑 `KC_AssignWeldSidesW2`（看板 4 固定 `-`） |
| `src/mAggregate.bas` | 同物料去重聚合（跳过 `_dup` 行） |
| `src/mValidate.bas` | 校验问题、源数据缺项与来源追溯生成 |
| `src/mPipeline.bas` | 无界面核心流水线（含会谈级解析缓存），对应 `core/pipeline.py` |
| `src/mFileDialog.bas` | Win32 `comdlg32.GetOpenFileNameW` / `GetSaveFileNameW` 原生 Unicode 文件对话框（32/64 位 `PtrSafe`） |
| `src/mUI.bas` | 「操作台」按钮宏、初始看板 W1/W2/W3 必填与格式化校验、项目名清洗、进度条、错误恢复与摘要回显 |
| `src/mExport.bas` | 工作表 2 结果页与六个辅助页批量写入（分批 `Union` 着色、保留 `版本日志`）、文本格式 `@` 与商务深藏青版式 |
| `src/ThisWorkbook.vba.txt` | 打开工作簿时默认定位到「操作台」并隐藏网格线 |
| `tools/gen_config_vba.py` | JSON → `mConfig.bas`；非 GBK 字符使用 `ChrW` 保持 Unicode |
| `tools/build_console_base.py` | 使用 openpyxl 绘制商务深藏青 `#1E3A5F` 操作台、粘贴线表/粘贴EBOM 双示例区、默认可见 43 列表头 `MBOM` 表及静态「版本日志」页签 |
| `tools/inject_vba.ps1` / `add_console_shapes.ps1` | 经 Excel/WPS COM 注入 UTF-8 VBA 模块并添加 10 个原生 Shape 按钮绑定宏 |
| `tools/build_release.py` | 一键全自动构建 `macro/dist/回路表转MBOM_v1.1.6.xlsm` |
| `tools/run_generate.ps1` / `run_named.ps1` | 自动化回归验收购用：通过 COM 调用 `W2M_TestGenerate` 或任意命名宏 |

## 操作台契约

- 固定工作表：`操作台`、`粘贴线表`、`粘贴EBOM`、`MBOM`（未生成前展示标准 43 列表头与引导行，生成后自动替换为 `<项目名称>MBOM待核对`）、`版本日志`；生成结果后输出 `<项目名称>MBOM待核对` 与 6 个校验辅助页（并完整保留 `版本日志`）。
- 隐藏状态列：
  - `AA1:AA3`：已选线表、EBOM、点位表路径（或粘贴区模式标识）
  - `AA4`：最近成功/错误状态（`OK: ...` / `ERR: ...`）
  - `AA5:AA7`：手动选表确定的工作表名称，生成时复用不再重复弹窗
- 输入单元格：
  - `D30:I30`：项目名称（≤31 字符，自动去非法字符）
  - `D33:F33` / `G33:I33` / `J33:L33`：W1 / W2 / W3 完整初始看板（文本格式 `@`，必填，后缀数字流水支持任意长度进位）
- 10 个原生 Shape 按钮：
  1. `btnClearSelections` → `W2M_ClearSelections`（「清除已选」）
  2. `btnPickWirelist` → `W2M_PickWirelist`（「选择线表…」）
  3. `btnPickEbom` → `W2M_PickEbom`（「选择 EBOM…」）
  4. `btnDownloadPointsTpl` → `W2M_DownloadPointsTpl`（「下载点位表模板」）
  5. `btnPickPoints` → `W2M_PickPoints`（「选择点位表…」）
  6. `btnPasteWirelist` → `W2M_PasteWirelist`（「粘贴线表并生成」）
  7. `btnPasteEbom` → `W2M_PasteEbom`（「粘贴 EBOM」）
  8. `btnGenerateMbom` → `W2M_Generate`（「生成 MBOM」）
  9. `btnExtractByConfig` → `W2M_MatrixMbomToHorizMbom`（「矩阵MBOM转横版MBOM」，保留 `W2M_ExtractByConfig` / `ExtractHeadersToEColumn` 兼容入口）
  10. `btnCheckUpdate` → `W2M_CheckUpdate`（「检查更新」）
- 自动验收入口：`W2M_TestGenerate(src, ebom, points, projectName, refreshPreview)`（不弹文件框；日常操作直接点按钮即可）。

## 一键构建 `.xlsm`

> 前提：Windows 桌面版 WPS 表格或 Microsoft Excel，且已勾选「信任对 VBA 工程对象模型的访问（AccessVBOM）」，并安装 `openpyxl`。

```powershell
python -X utf8 macro\tools\build_release.py
```

构建完成后产出 `macro/dist/回路表转MBOM_v1.1.6.xlsm`。
