# wire2mbom · 纯 VBA 表格宏版（v1.0.0）

本目录是「线表转 MBOM」的可维护宏源代码。交付给使用者的成品是单个 `.xlsm`：
`macro/dist/wire2mbom_macro_v1.0.0.xlsm`（构建产物，`dist/` 不入 git）。
运行时不需要 Python、exe、JSON 文件或网络；VBA 与内置配置直接保存在工作簿的 `vbaProject.bin` 中。

## 目录

| 路径 | 作用 |
| --- | --- |
| `src/mConfig.bas` | 自动生成的内置规则与模板（与 Python 读同一份 `config/*.json`） |
| `src/mUtil.bas` | 字典、Unicode/数值安全文本化、正则、稳定比较与可选诊断日志 |
| `src/mRules.bas` | `core/rules.py` 的 VBA 版：分类、颜色、线径、配置权重、焊点规则 |
| `src/mReader.bas` | `core/reader.py`：只读打开源工作簿、自适应选表/表头/别名/变体、合并单元格、元信息 |
| `src/mTransform.bas` | `core/transform.py`：构造 43 列行、焊点/配置组展开、双绞压接大组、排序、统计、`siehe` 合压 |
| `src/mGround.bas` | `core/ground.py`：只认点位表的搭铁连通大组 |
| `src/mEbom.bas` | `core/ebom.py`：只读 EBOM A..W 生产列，补端子/Jetty/雨塞/工艺；多焊点 `&` 全量保留 |
| `src/mPoints.bas` | `core/points.py`：压接/搭铁点位读取 |
| `src/mCoding.bas` | `core/coding.py`：看板 1~3 占位码（未改既定分组逻辑） |
| `src/mAggregate.bas` | `core/aggregate.py`：同物料聚合 |
| `src/mValidate.bas` | `core/validate.py` 与 `pipeline._source_gaps/_trace`：校验、缺项、追溯 |
| `src/mPipeline.bas` | 无界面核心流水线，对应 `core/pipeline.py` |
| `src/mFileDialog.bas` | Win32 `comdlg32.GetOpenFileNameW` 原生 Unicode 文件选择，32/64 位 `PtrSafe` |
| `src/mUI.bas` | 「操作台」按钮宏、文件预览、项目名清洗、进度/错误恢复、成功摘要 |
| `src/mExport.bas` | 工作表 2 结果页与六个辅助页的批量写入、文本格式、配色与版式 |
| `src/ThisWorkbook.vba.txt` | 打开时回到操作台并隐藏网格线 |
| `tools/gen_config_vba.py` | JSON → `mConfig.bas`；非 GBK 字符（↔、✓）用 `ChrW` 保持 Unicode |
| `tools/build_console_base.py` | 用 openpyxl 绘制操作台静态卡片、颜色与隐藏内部状态列 |
| `tools/inject_vba.ps1` / `add_console_shapes.ps1` | 开发期经 Excel/WPS COM 注入 VBA、添加原生 Shape 按钮并绑定宏 |
| `tools/build_release.py` | 一键重建 `.xlsm` |
| `tools/run_generate.ps1` | 自动化验收用：经 COM 调用 `W2M_TestGenerate`；日常使用直接点击按钮即可 |

## 操作台约定

- 工作表 1 固定名 `操作台`，是唯一固定控制台；工作表 2 由 `UI_MakeSheetName` 生成 `项目名称 + "MBOM待核对"`。
- `AA1:AA3` 保存已选线表、EBOM、点位表路径；`AA4` 保存最近成功/错误状态（隐藏辅助列，便于自动化核验）。
- `E22` 为可编辑项目名；自动取图纸号，否则车型/文件名，最后 `未命名项目`。
- 五个按钮均为原生 Shape（`Name`：`btnPickWirelist`、`btnPickEbom`、`btnPickPoints`、`btnClearSelections`、`btnGenerateMbom`），绑定到 `W2M_*` 公共宏；无 ActiveX。
- `W2M_TestGenerate(src, ebom, points, projectName, refreshPreview)` 是测试入口，不弹文件对话框；正常操作不要直接调用它。
- 生成成功时 `RESULT=OK: <工作表名>`；失败时给出中文原因，不覆盖已有结果页。短暂改变 ScreenUpdating/EnableEvents/DisplayAlerts/Calculation 的状态均在退出前恢复。
- 仅在开发诊断时设置环境变量 `W2M_TRACE` 为日志文件路径，然后启动宿主；不设置时诊断调用立即返回，不写外部文件。

## 重建

环境：Windows、带 VBA 工程访问权限的 WPS Office 或 Microsoft Excel、Python 3.12 + `_handover/deps/openpyxl`。

```powershell
$root = "D:\项目总库\03_线束工艺\线表转MBOM"
$py = "C:\Users\Dream\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
$env:PYTHONPATH = "$root\_handover\deps"
& $py -X utf8 "$root\wire2mbom\macro\tools\build_release.py"
```

产物默认写入 `macro/dist/wire2mbom_macro_v1.0.0.xlsm`（不入 git）。开发机需要通过受信任位置/宏设置临时允许 `VBProject` 注入；该设置只用于构建，对成品使用者不适用。

规则同步：修改 `config/business_rules.json` 或 `config/templates/*.json` 后重新运行 `build_release.py`，`mConfig.bas` 会重新生成。不要在 `mConfig.bas` 手动改配置。其他业务模块改动请在 Python/`macro` 两端同步并跑逐格回归。

## 已实测验证（2026-12-17，WPS 12.1.0.30321 / VBA 7.1）

成品副本由真实 WPS COM 打开 → 执行按钮/测试宏 → 保存 → 用 openpyxl 重新读取并与 Python 3.12 黄金输出逐格比较。

| 场景 | 输入 | 输出（工作表 2；含分隔行） | 七个输出页差异 |
| --- | --- | --- | --- |
| S1 无 EBOM | 真实样例 8320131FJ1 | 977 行 / 12 变体 / 55 列；1102 行网格 | 0 |
| S2 仅 EBOM | 真实样例 + 合成 EBOM（30 条有效数据行映射为 maps.rows=33，含同值/异值/单侧缺失多焊点） | 977 行 / 55 列 | 0 |
| S3 EBOM + 点位表 | 真实样例 + 合成 EBOM + 合成点位表（6 压接点、12 搭铁点） | 986 行 / 12 变体 / 55 列；1116 行网格 | 0 |
| S4 仅点位表 | 真实样例 + 合成点位表 | Python 基准 986 行 / 55 列 | 未单独实跑宏 S4；由 S1（无 EBOM）与 S3（点位表）交叉覆盖，不把它记为已对照 |
| S5 通用夹具 | 合成 7 行、双语别名、下移表头到第 3 行、全角括号、2 个变体、前导零、`siehe` 双侧改写、待确认合压 | 7 行 / 45 列 | 0 |
| S6 零变体夹具 | 与 S5 同数据去掉两个变体列 | 7 行 / 43 固定列，`来源追溯` 配置组空值保持空白 | 0 |

最终交付 `.xlsm` 的实际运行结果与差异报告保存在 `_handover/macro_work/evidence/`（客户真实数据及证据不进公开仓库）。S6 曾在 08:42 构建上发现 `来源追溯` 配置组空值被宏写成 `-`；已修为保留空串并重建最终版，重建后 S6 七个输出页差异 0。最终重建版还重新实跑了 S1、S3 与 S5（见证据目录同名报告）。

实测多焊点（S3 成品工作簿直接读回）：

- `BDS010&BDS012` → `处理方式=TM-1011000&TM-1011000`，Jetty 同理重复两份；绝缘 `YL1064&YL1064`。
- `BDS228&BDS202` → `TM-1011000&TM-1011003`；绝缘 `YL1064&1GM 972 913`、`1TP-00392&1ST-00008-50`。
- `BDS403&BDS110`（仅 BDS110 存在于夹具）→ `-&TM-1011000`、`-&1TM-00502`、`-&YL1064`、`-&1TP-00392`。
- `BDS404&BDS111` 均缺失 → 四个字段保持 `-`。
- `BDS181&BDS184` 同值 → 重复 `&`；`BDS182&BDS185` 异值 → 两侧独立。

其他实测：

- `FD_PickExcel` 用 Win32 `GetOpenFileNameW` 弹出原生 `#32770` 文件对话框；点取消返回空并正常退出；输入完整中文长路径并确认后逐字返回正确路径，不触发 WPS 云文档窗口、不闪退。
- `UI_MakeSheetName`：`F57A→F57AMBOM待核对`，非法字符清除；40 个汉字截为 24 个汉字 + 后缀共 31 字符；空/空白→`未命名项目MBOM待核对`。
- 同一工作簿已生成 `SYNTH123MBOM待核对` 后切换真实线表并手输 `F57A`，保存后仅一张结果页 `F57AMBOM待核对`，所有输出页与 Python 无 EBOM 基准差异 0；无旧项目残留。
- 保存重开：8 张表、5 个 Shape 按钮及 `OnAction`、VBA 工程 `vbaProject.bin`、网格线关闭均保留；打开默认回操作台。
- 无选区直接生成：状态“需处理”，中文原因写入界面，不新增结果页；恢复正常 ScreenUpdating/EnableEvents/Calculation。
- 版式程序化核对：结果页冻结 `A2`、自动筛选覆盖 `A1:BC{末行}`、数字格式 `@`、表头 `#0F5C63/#FFFFFF/微软雅黑11加粗`、数据 10pt `#0F172A`、分隔行 `#F3F6FA` 且 D 列日期深青加粗、`siehe` 浅青底粗斜体、辅助页同色系；截图 `_handover/macro_work/evidence/final_console_100pct.png`、`final_result_sheet_65pct.png` 为真实 WPS 窗口捕获（1920×1200）。

## 已知边界

- 只在本机 WPS 12.1.0.30321/VBA 7.1 实机执行；未在 Microsoft Excel 或其他 WPS 版本实机跑过。32 位 Office 的分支已写 `#If VBA7` 但未在 32 位进程实测。
- 真实样例 854 源行的端到端约 76~82 秒（无预览、含保存；WPS COM/公式引擎在后台），加上预览读表约 95~102 秒。大表性能受 WPS VBA 解释执行影响，未做并发或多工作簿压力测试。
- 本机 WPS VBA 的 `Format$` 数值分支会卡住，因此数值转文本统一用 `SafeNumText`/模块内安全实现；WPS 的横向对齐常量接受 `-4131`（读取原 left 对齐的值），不接受 `-4139`，控制台 UI 已按 WPS 实测修正。
- `AscW` 返回带符号 16 位字符码；凡涉及中文/全角字符范围判断一律用 `And &HFFFF&` 转无符号 Long，否则中文首尾会被误判为控制字符。
- `.xls` 源线表由宿主 WPS 直接打开；实机测试主样例与合成夹具是 `.xlsx`，未另造二进制 `.xls`。若 WPS 对伪装成 `.xls` 的 HTML/XML 宽容打开，宏版行为可能与 Python 嗅探提示不同，遇到时请另存为 `.xlsx`。
- 没有客户真实 EBOM/点位大表示例，相关接口与端到端使用明确标为“合成”的夹具；不得据此宣称真实 EBOM 业务全量覆盖。未做宏数字签名；组织策略禁用 VBA 时需管理员处理。
- 当前交付为源码提交与本地 `.xlsm` 构建；`dist` 二进制被 `.gitignore` 忽略，不提交到公开库。客户真实线表、合成夹具和生成结果均在 `_handover/macro_work/`（仓库外）。
