# wire2mbom · 纯 VBA 表格宏版（v1.0.1）

本目录是「线表转 MBOM」的可维护宏源代码。交付给使用者的成品是单个 `.xlsm`：
`macro/dist/wire2mbom_macro_v1.0.1.xlsm`（构建产物，`dist/` 不入 git）。
运行时不需要 Python、exe、JSON 文件或网络；VBA 与内置配置直接保存在工作簿的 `vbaProject.bin` 中。

## 目录

| 路径 | 作用 |
| --- | --- |
| `src/mConfig.bas` | 自动生成的内置规则与模板（与 Python 读同一份 `config/*.json`） |
| `src/mUtil.bas` | 字典、Unicode/数值安全文本化、正则、稳定比较与可选诊断日志 |
| `src/mRules.bas` | `core/rules.py` 的 VBA 版：分类、颜色、线径、配置权重、焊点规则 |
| `src/mReader.bas` | `core/reader.py`：只读打开源工作簿、自适应选表/表头/别名/变体、合并单元格、元信息 |
| `src/mTransform.bas` | `core/transform.py`：构造 43 列行；双绞大组（同压接点+同TW）与普通压接大组（共享压接点并查集，含 A&B 过桥传递）分别按配置列回路号集合拆组；排序、统计、`siehe` 合压 |
| `src/mGround.bas` | `core/ground.py`：只认点位表的搭铁连通大组 |
| `src/mEbom.bas` | `core/ebom.py`：只读 EBOM A..W 生产列，补端子/Jetty/雨塞/工艺；非BDS（SP/SC/SPAU…）压接点处理方式可补，GB搭铁排除；多焊点 `&` 全量/同值重复/缺失占位 |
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
# 在仓库根目录（或已解包的构建环境）执行；Python 需可导入 openpyxl
python -X utf8 macro/tools/build_release.py
```

产物默认写入 `macro/dist/wire2mbom_macro_v1.0.1.xlsm`（不入 git）。开发机需要通过受信任位置/宏设置临时允许 `VBProject` 注入；该设置只用于构建，对成品使用者不适用。

规则同步：修改 `config/business_rules.json` 或 `config/templates/*.json` 后重新运行 `build_release.py`，`mConfig.bas` 会重新生成。不要在 `mConfig.bas` 手动改配置。其他业务模块改动请在 Python/`macro` 两端同步并跑逐格回归。

## v1.0.1 逻辑修复（2026-12-17 下午）

- **普通压接线过桥线**：`expand_weld_rows/TR_ExpandWeldRows` 不再把普通压接线预先展开或标记为孤立 `_bridge`；`apply_config_grouping/TR_ApplyConfigGrouping` 用并查集按每行 `焊点代号` 拆出的压接点连通（过桥 A&B 同时连接两端）。纯普通大组按配置列实际 X 的回路号集合拆组；行只在自身有 X 的组输出、保留 `A&B`，同一原始线复制件 `_dup` 仅首次计入汇总；与双绞压接点共享端点的整个连通普通大组传递并入双绞大组。看板/排序/校验/汇总统一走 override `_grp_key`，看板编码格式规则未改。
- **EBOM 非 BDS 压接点**：`ebom.py` 的 `_is_press_point/_is_press_point_code` 与 `mEbom.bas` 的 `EB_IsPressPoint/EB_IsPressPointCode` 取消 BDS 前缀限制；孔位 R/L 或 BDS 等非 GB 点端可查 `terminal_by_point`，多点按 `&` 全量对齐、同值重复、缺侧 `-`；超声波焊无记录自然保持 `-`；GB 搭铁点不填处理方式。
- **默认模板升级**：Python `loader.config_dir/ensure_user_config` 在旧用户目录自动补齐缺失的 `00_auto_wirelist.json`，默认模板始终优先 `auto_wirelist`（即使目录只有旧 f57a），显式 f57a 仍兼容；旧 `business_rules` 升级追加新别名且保留用户条目。
- **VBA 细微同步**：`mReader.RD_NormLoose` 标点过滤包含 ASCII 95 `_`；`mExport` 的 `生成说明` 整页 `NumberFormat="@"`，计数等保持文本类型。未改 `mFileDialog.bas`、`mUI.bas`、`mCoding.bas`。
- **控制台 UI 增强**（同日第二轮）：底部两行补作者信息（作者：Dream · 主页 `https://dream.learnpro.com.cn`）与仓库公开地址（Gitee `https://gitee.com/yangchenzhao1/convert-wire-list-to-mbom`、GitHub `https://github.com/a850395344/convert-wire-list-to-mbom`），纯文本可直接复制，不插超链接避免安全提示；数据源卡与项目卡之间新增「下载点位表模板」按钮（Shape `btnDownloadPointsTpl` → `W2M_DownloadPointsTpl` → `PT_ExportTemplate`），生成与桌面 Python 软件 `core.points.write_template` 完全一致的三页签模板（压接线点位 / 搭铁线点位 / 填写说明），弹原生「另存为」对话框默认存到成品同目录、重名自动加序号；生成时 `UI_Progress` 在 E24:L24 画单元格条形进度条（7 列轨道，按百分比填充主色，100% 变成功色 `#10B981`），与 E25:L26 状态文字和状态栏同步；`mUI.bas` 颜色统一为模块常量（`UI_C_PRIMARY` 等 13 个），不再散布十六进制魔法数字。未改 `mFileDialog.bas` 原生对话框与选择框逻辑。

回归测试（公开仓库只含合成数据）：`pytest tests -v` 31 passed；`run_tests.py` 23/23。旧 F57A 样例行数仍862/总组101/压接组68，普通线跨组复制件不再重复计入物料，聚合物理数量由旧848修正为821。新增 `test_press_bridge_nonbds.py`（普通过桥大组/配置拆分/传递/看板/聚合、SP/SC/SPAU同异值/缺侧/GB排除）及 `test_template_upgrade.py`。

最终 v1.0.1 还在本地用真实客户线表/真实 EBOM 及既有回归样例分别实跑，并与修改后的 Python 黄金输出完成七页值+存储类型逐格核对；具体客户数据、输出行、结果与证据只保存在仓库外 `_handover/macro_work/round2/evidence/`，不提交公开库。公开仓库仅保留不含客户数据的合成回归用例。
最终 v1.0.1 还在本地用真实客户线表/真实 EBOM 及既有回归样例分别实跑，并与修改后的 Python 黄金输出完成七页值+存储类型逐格核对；具体客户数据、输出行、结果与证据只保存在仓库外 `_handover/macro_work/round2/evidence/`，不提交公开库。公开仓库仅保留不含客户数据的合成回归用例。

## v1.0.3 复制粘贴输入 + 导通表式 UI（2026-12-17）

- **复制粘贴输入**：控制台新增「04 复制粘贴输入」卡片，配套「粘贴线表」/「粘贴EBOM」两张粘贴工作表（模仿导通表 V4.6 `input` sheet 设计）：从 Excel/WPS 复制回路表或 EBOM 区域，粘贴到对应工作表 A1，点「粘贴线表并生成」即可生成 MBOM，无需先保存文件。
- `W2M_PasteWirelist` / `W2M_PasteEbom`：把粘贴区写到临时 `.xlsx`，再走与「选择线表」完全相同的 `RD_Read` / `PL_Run` 处理路径，结果与文件导入 100% 一致。
- `mExport.bas` 生成后保留粘贴工作表（不删除 `粘贴线表` / `粘贴EBOM`），下次生成可继续复用已粘贴数据；生成后活动单元格自动定位到结果页 `A2`。

### WPS 实机回归（v1.0.3）

- 文件导入：真实线表 `8325003CDE8400` + 真实 EBOM，七个输出页值差异 0（TOTAL_DIFF 0）；`8320131FJ1` 无/有点位表亦 TOTAL_DIFF 0。
- 复制粘贴导入：同一真实线表 + 真实 EBOM，结果页 `8325003CDE8400MBOM待核对` 与文件导入逐格一致（数据区值差异 0）；`8320131FJ1` 无/有点位表同样 TOTAL_DIFF 0。
- `pytest tests -v`：32 passed；`run_tests.py`：23/23。


## v1.0.0 已实测验证（2026-12-17，WPS 12.1.0.30321 / VBA 7.1，历史记录）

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
- v1.0.1 已用本地真实 EBOM 文件实跑（未提交）；点位表场景仍使用明确标注的合成点位夹具，不代表真实点位主数据全量验证。未做宏数字签名；组织策略禁用 VBA 时需管理员处理。
- 当前交付为源码提交与本地 `.xlsm` 构建；`dist` 二进制被 `.gitignore` 忽略，不提交到公开库。客户真实线表、合成夹具和生成结果均在 `_handover/macro_work/`（仓库外）。
