# 线表转 MBOM（wire2mbom）

线束行业 Windows 单机工具：导入**回路表（线表）Excel**，按可配置业务规则生成**教程版 MBOM**（43 列 + 变体列），支持校验、预览、导出、日志、历史记录与 Gitee 在线更新。

> 核心转换逻辑与界面完全分离：`src/wire2mbom/core/` 可单独用 CLI / pytest 运行，不依赖 PySide6。

---

## 1. 目录结构

```
wire2mbom/
├─ run_gui.py                  # GUI 开发期启动器（python run_gui.py）
├─ run_cli.py                  # CLI 启动器（python run_cli.py convert ...）
├─ run_tests.py                # 不依赖 pytest 的冒烟测试（20+ 项）
├─ pyproject.toml
├─ requirements.txt
├─ config/                     # 全部业务规则（JSON，可改不用改代码）
│  ├─ business_rules.json      # 材料词表 / 焊点规则 / 分组 / 聚合 / 看板编码 / 样式
│  ├─ templates/
│  │  └─ f57a_wirelist.json    # 线表模板（表头行 / 列名 / 变体列）
│  ├─ updater.json             # Gitee 更新源（公开信息）
│  └─ updater.local.json       # 私人令牌（已 gitignore，不会提交/打包）
├─ src/wire2mbom/
│  ├─ config/loader.py         # 配置定位与加载
│  ├─ core/                    # ★ 核心业务（无 UI 依赖）
│  │  ├─ reader.py             # Excel 读取：合并单元格、表头定位、列名映射、变体列
│  │  ├─ rules.py              # 规则引擎（材料分类/颜色/线径/焊点判断）
│  │  ├─ transform.py          # 转换 + 分组（焊点×配置组、过桥组、排序、合压）
│  │  ├─ validate.py           # 校验（错误定位到 源表行 + 字段）
│  │  ├─ coding.py             # 看板号编码（Wn+项目5位+部位1位+流水5位，缺地址数据给占位码）
│  │  ├─ aggregate.py          # 相同物料聚合（数量=根数）
│  │  ├─ pipeline.py           # 流水线：读取→校验→转换→编码→聚合→导出
│  │  └─ export.py             # Excel 导出（MBOM + 6 个辅助页）
│  ├─ storage/                 # SQLite（历史/设置/模板/看板地址）+ 日志
│  ├─ ui/                      # PySide6 界面（main_window / worker / settings）
│  ├─ updater/                 # Gitee 检查/下载 + 独立 Updater
│  └─ cli.py
├─ tests/test_core.py          # pytest 用例
└─ packaging/                  # PyInstaller / Nuitka 打包脚本与 spec
```

## 2. 环境与安装

- Windows 10/11，Python **3.12+**（PySide6、openpyxl、xlrd、pandas）
- 不需要安装 Microsoft Office，不使用 COM

```powershell
cd wire2mbom
python -m venv .venv
.\.venv\Scripts\activate
pip install -r requirements.txt
# 开发/测试再装：pip install pytest pyinstaller
```

## 3. 运行

```powershell
# 界面
python run_gui.py

# 只跑核心 CLI（无界面，方便批处理/验证）
python run_cli.py convert --src "D:\...\8320205FJ1_地板线束总成_回路表.xls" --out "D:\...\MBOM.xlsx"
python run_cli.py templates
python run_cli.py check-update
```

界面流程：**打开线表 → 选模板 → 转换 → 看「校验问题/预览/物料汇总/来源追溯」→ 导出 MBOM**。

## 4. 测试

```powershell
python run_tests.py          # 不依赖 pytest 的冒烟测试（推荐先跑这个）
python -m pytest tests -q    # pytest 用例（需要 pip install pytest）
```

样例回归口径（已与人工确认的 V1.1 逐格一致，仅看板号列由 `-` 变为占位码）：
816 行线 → 849 输出行（33 行配置组复制）、140 分隔行、139 组、焊点行 380、过桥组 11、
BDS018 2 组/7 行、BDS137 2 组/8 行、BDS265 2 组/15 行、BDS207 1 组/5 行。

## 5. 输出内容

`*.xlsx` 共 7 页：

| 页 | 内容 |
| --- | --- |
| MBOM | 教程版 43 列（A..AQ）+ 12 个变体列；材料类别分段、组间空行 |
| 缺项清单 | 43 列逐列填充数/缺口数/需要的数据源 |
| 合压待确认 | 同孔位同端子但配置不同（可能是配置互斥替代线） |
| 源数据缺项 | 源表本身缺内容（端子/规格/颜色/客户号/变体标记） |
| 物料汇总 | 相同物料聚合（可配置键）+ 数量 + 回路号 + 源表行号 |
| 来源追溯 | 输出行 → 源表行 → 分组/看板号 |
| 生成说明 | 本次转换规则说明与统计数据 |

## 6. 配置说明（改配置不用改代码）

### 6.1 线表模板 `config/templates/*.json`

每换一种线表格式，复制一份模板改这几项：

- `header_row`：表头在第几行（1 开始）
- `data_start_row`：数据起始行
- `variants.start_col` / `variants.count`：变体列起始列和个数
- `required_fields`：必填列（缺失直接报错）
- `meta_rules`：车型/日期/版本等表头元信息怎么取
- `reader_engine`：`openpyxl`（默认，保留合并单元格）或 `pandas`（大文件更快）
- 列名不固定时，用 `business_rules.json` 的 `field_aliases` 配置别名（如「回路号/线号/回路编号」）

### 6.2 业务规则 `config/business_rules.json`

| 配置项 | 作用 |
| --- | --- |
| `material_rules` | 材料名称词表与判定顺序（单线/压接线/双绞线TW/双绞压接线TW/屏蔽线MC/屏蔽层引线/天线/铝线/气囊总成） |
| `weld` | 压接点判定：孔位 ∈ {R,L}；过桥线用 `&` 连接；备注焊点正则 |
| `weld_categories` / `grouped_categories` | 哪些类别按组拆分 |
| `aggregation.keys` | 相同物料聚合键（默认 材料名称+规格+颜色+绞后长度+端子1+端子2） |
| `kanban` | 看板号编码规则：`W{level}{project}{area}{seq:05d}`、项目号取图纸号第 4~8 位、部位、流水起始 |
| `complex_weld` | 复杂焊点判据（含双绞压接线/屏蔽线/线径≥2.5 → 看板3） |
| `mbom_output` | 43 列列名、列宽、字体/边框/打印设置、各页名称、缺项原因说明 |

### 6.3 看板号地址数据

现在 `kanban.address_data_present=false`：看板号 1~4 生成**占位码**并给校验警告（不可直接投产）。
地址数据到位后：

1. 把 `address_data_present` 改成 `true`；
2. 把地址数据导入 SQLite 表 `kanban_address(level, key, code)`（key 规则与代码一致：看板1=回路号/图纸号，看板2/3=组键，看板4=变体组合）；
3. 程序自动优先查表。

## 7. 数据存储与日志

- SQLite：`%LOCALAPPDATA%\wire2mbom\wire2mbom.sqlite3`（打包版）或 `wire2mbom/userdata/`（源码版）
  - 表：`runs`（转换历史）、`issues`（问题）、`settings`、`templates`、`kanban_address`、`logs`
- 日志：`%LOCALAPPDATA%\wire2mbom\logs\app.log`（2MB×5 轮转）；界面「日志」页实时显示

## 8. 打包 exe（onedir 优先）

### PyInstaller（推荐）

```powershell
powershell -ExecutionPolicy Bypass -File packaging\build_pyinstaller.ps1
```

产物：
- `dist\wire2mbom\wire2mbom.exe`（主程序，onedir，双击即用）
- `dist\wire2mbom\Updater.exe`（独立更新器）
- `packaging\release\wire2mbom-<version>.zip`（发布包）

### Nuitka（备选）

```powershell
powershell -ExecutionPolicy Bypass -File packaging\build_nuitka.ps1
```

产物目录 `dist_nuitka\run_gui.dist\` 即 onedir 发布包（含 `wire2mbom.exe` 与 `Updater.exe`）。

> 打包脚本最后会**删除发布目录里的 `config\updater.local.json`**（令牌不进发布包）。

## 9. 在线更新（Gitee Release）

- 主程序启动时（可在设置里关）调用 Gitee API 检查最新 Release：
  `https://gitee.com/api/v5/repos/<owner>/<repo>/releases/latest`
- 发现新版本 → 提示 → 下载 `wire2mbom-<version>.zip` → 启动 `Updater.exe` → 主程序退出
- `Updater.exe`：等主程序退出 → 解压 → 覆盖（保留 `config/`、`userdata/`、`logs/`）→ 重启主程序

发布流程：

1. 改 `src/wire2mbom/version.py` 的 `__version__`（如 `1.0.1`）；
2. 跑 `packaging\build_pyinstaller.ps1`；
3. Gitee 建 Release：tag `v1.0.1`，上传 `packaging\release\wire2mbom-1.0.1.zip`（资产名必须是 `wire2mbom-1.0.1.zip`，与 `updater.json` 的 `asset_pattern` 一致）；
4. 用户端启动即可收到更新。

当前仓库：`https://gitee.com/yangchenzhao1/convert-wire-list-to-mbom`（公开）。

> ⚠️ **安全提示**：私人令牌已写入 `config/updater.local.json`（已 `.gitignore`、打包脚本会删除）。由于令牌曾在聊天里明文出现过，建议到 Gitee「设置 → 私人令牌」**重置一次**，再把新令牌填进该文件。

## 10. 已知待补（与业务确认）

| 项 | 状态 |
| --- | --- |
| 看板号 4/3/2/1 真实编码 | 待导线地址系统数据（目前占位码 + 校验提示） |
| Jetty 码 6 列（线束型号/客户号/端子/雨塞/处理方式/绝缘方式） | 待物料主数据 |
| 下料长度余量（图面尺寸+护套余量+加长量） | 当前=净长度，待 ME 规则 |
| 焊点工艺（处理方式/绝缘方式） | 待工艺给中压端子/超声波/胶带/热缩管 |
| 屏蔽层引线 MC231 归类 | 当前按「屏蔽层引线」，如应为「屏蔽线MC231」改 `material_rules` 即可 |
| 天线/气囊「仅第一行写型号」 | 当前每行都写，正式版按备注总成号分组处理 |

## 11. 常见问题

- **读不了 .xls**：`pip install xlrd`；或把线表另存为 .xlsx。
- **模板不匹配（找不到列）**：检查模板 `header_row` 和列名别名；程序会在表头附近 10 行自动找表头。
- **导出文件被占用**：程序自动改名 `xxx_1.xlsx`，不会覆盖失败。
- **界面卡顿**：转换在后台线程执行，进度条实时显示；大线表也只读一遍 Excel。
- **转换结果和旧版不一致**：`python run_tests.py` 自检口径（849 行/140 分隔/139 组），逐格对比可用「来源追溯」页。
