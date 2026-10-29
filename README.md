# 线表转 MBOM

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
│  ├─ ui/                      # PySide6 界面
│  │  ├─ theme.py              # 设计变量 + 全局 QSS（改颜色/圆角/字号只改这里）
│  │  ├─ widgets.py            # 步骤指示器 / Toast / 指标块 / 空状态
│  │  ├─ animations.py         # 三处基本动效（可关闭）
│  │  ├─ main_window.py        # 主窗口（控制台 + 工作台）
│  │  └─ changelog_dialog.py   # 版本日志
│  ├─ updater/                 # Gitee 检查/下载 + 独立 Updater
│  └─ cli.py
├─ tests/test_core.py          # pytest 用例
└─ packaging/                  # PyInstaller / Nuitka 打包脚本与 spec
```

## 1.1 两种用法

- **单文件绿色版（推荐给一线）**：Gitee Release 下载 `wire2mbom-<ver>.exe`，双击即用，不安装、不要管理员；启动有闪屏，首次约 2 秒。
- **目录版 / 安装包**：zip 解压或 setup 安装；适合需要固定目录/给多台机器统一部署的场景。
- **点位表（搭铁分组必传）**：线表之外上传「压接线点位 / 搭铁线点位」表。搭铁点只认这份表，不传就不做搭铁分组；上传后从搭铁点补齐相连压接点，再按配置拆分。模板含压接点方向、看板级别、搭铁点编号。

## 1.2 EBOM 补全（可选）

- 导入卡片增加「EBOM（可选 · 补端子/工艺）」；
- EBOM 只读取 **A..W 列**，W 之后（配置列等）忽略；
- 只用生产列：`Jetty No.(生产)` / `SPN(生产)` / `Supplier(生产)`；
- 自动补：
  - 压接钉 BDS 端子的 `处理方式` / `处理方式Jetty码`；
  - 连接器端 `端子1/2Jetty码`；
  - `雨塞1/2Jetty码`；
  - 胶带/收缩管的 `绝缘方式` / `绝缘方式Jetty码`；
  - 搭铁端端子补，但处理方式不填。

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

快捷键：打开 `Ctrl+O`、转换 `Ctrl+Enter`、导出 `Ctrl+E`、版本日志 `Ctrl+L`、检查更新 `F5`；
也可以把 `.xls/.xlsx` 直接拖进窗口。

## 4. 测试

```powershell
python run_tests.py          # 不依赖 pytest 的冒烟测试（推荐先跑这个）
python -m pytest tests -q    # pytest 用例（需要 pip install pytest）
```

实测结果（本机已跑通，依赖已安装）：

环境：Python 3.12.14 / PySide6 6.12.0 / xlrd 2.0.2 / pytest 9.1.1 / PyInstaller 6.22.3。

- `python -m pytest tests -q` → **9 passed**；
- `python run_tests.py` → **23/23 通过**；
- 界面真实运行（离屏 Qt）：849 行 / 0 错误 / 1 警告，四页签有数据，Toast/版本日志/设置正常；
- 截图证据：`docs/screens/`（含改造前 `00-before-ui.png`）；
- 打包 exe：`dist/wire2mbom/wire2mbom.exe` 启动正常（写日志/建 SQLite/读配置）；
- 安装包：`wire2mbom-setup-1.2.2.exe`（管理员权限，装 Program Files）与 `wire2mbom-setup-1.2.2-user.exe`（仅当前用户，不弹 UAC）均已编译。

样例回归口径（v1.3.9 最终双绞分组规则）：
816 行线 → 862 输出行（大组 × 不同配置集合复制）、106 分隔行、105 组（双绞 17）、焊点行 393、
物料汇总数量合计 848（按回路号去重）、过桥线 13 条配置记录且无单独过桥组。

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

## 8. 界面与动效

白色协作工作台风格（三栏：图标栏 / 任务栏 / 内容区 / 右栏）：

- **图标栏**：工作台、打开线表、历史、日志、设置、帮助、检查更新；
- **任务栏**：当前线表、模板、最近转换（4 条）、快捷入口、版本；
- **工作区**：页头（标题 + 状态胶囊 + 历史/设置 + 导出/开始转换）→ 导入卡片（拖拽/文件信息 + 步骤条 + 进度）→ 结果卡片（MBOM 预览 / 校验问题 / 物料汇总 / 来源追溯 / 日志）；
- **右栏**：本次结果指标、看板分组小条、校验提醒（可跳转）、导出按钮（置底）。

设计变量集中在 `src/wire2mbom/ui/theme.py`；语义角色与组件规则见根目录 `DESIGN.md`，
方向、动效与验收清单见 `docs/UI设计说明.md`，实际运行截图在 `docs/screens/`。

三处基本动效：进度推进 + 数字滚动、页签/步骤切换、首次进入依次淡入；设置里可关闭「界面动效」。

## 9. 版本日志

- 顶栏「版本日志」（`Ctrl+L`）读取 `CHANGELOG.md`（Markdown 渲染），显示当前版本；
- CLI：`python run_cli.py changelog`；
- 在线升级时，Gitee Release 的更新说明会显示在更新确认框里；
- 发版流程：改 `version.py` → 更新 `CHANGELOG.md` → 打包 → Gitee Release。

## 10. 打包 exe（onedir 优先）

### PyInstaller（推荐）

读表自检：`dist\wire2mbom\wire2mbom.exe --selftest "线表.xls"`，弹窗显示读取结果（行数/错误），结果同时写到 `%TEMP%\wire2mbom_selftest.json`。

```powershell
powershell -ExecutionPolicy Bypass -File packaging\build_pyinstaller.ps1
```

产物：
- `dist\wire2mbom\wire2mbom.exe`（主程序，onedir，双击即用）
- `dist\wire2mbom\Updater.exe`（独立更新器）
- `packaging\release\wire2mbom-<version>.zip`（发布包）

### 安装包（Inno Setup，安装时请求管理员权限）

```powershell
# 先装 Inno Setup 6（https://jrsoftware.org/isdl.php），然后一键：
powershell -ExecutionPolicy Bypass -File packaging\build_installer.ps1
```

产物：
- `packaging\release\wire2mbom-setup-<version>.exe`：管理员安装（UAC，装到 `Program Files`）；
- `packaging\release\wire2mbom-setup-<version>-user.exe`：当前用户安装（不弹 UAC，装到 `%LOCALAPPDATA%\Programs\wire2mbom`）。

安装向导使用与主界面同一套白色 + 绿色视觉（`packaging/installer/assets/` 下的向导图与应用图标）。
- `PrivilegesRequired=admin`：**安装时向用户弹出 UAC，请求管理员权限**，装到 `Program Files\wire2mbom`；
- 创建开始菜单/可选桌面快捷方式，自带卸载程序；
- 发布包自动排除 `config/updater.local.json`（令牌不进安装包）。

### Nuitka（备选）

```powershell
powershell -ExecutionPolicy Bypass -File packaging\build_nuitka.ps1
```

产物目录 `dist_nuitka\run_gui.dist\` 即 onedir 发布包（含 `wire2mbom.exe` 与 `Updater.exe`）。

> 打包脚本最后会**删除发布目录里的 `config\updater.local.json`**（令牌不进发布包）。

## 10.1 版本号规则

版本号统一为 `MAJOR.MINOR.PATCH`，每一段只取 **0–9**：

- `1.3.9` 之后是 `1.4.0`，不是 `1.3.10`；
- `1.4.9` 之后是 `1.5.0`；
- 发版前同步 `version.py`、`pyproject.toml`、`packaging/version_info.txt` 和安装器版本号。

## 11. 在线更新（Gitee Release）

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

> 安全提示：仓库为公开仓库，**不需要令牌**；`config/updater.local.json` 已清空且打包时删除。
> 之前聊天里出现过的令牌建议到 Gitee 重置一次。

## 12. 已知待补（与业务确认）

| 项 | 状态 |
| --- | --- |
| 看板号 4/3/2/1 真实编码 | 待导线地址系统数据（目前占位码 + 校验提示） |
| Jetty 码 6 列（线束型号/客户号/端子/雨塞/处理方式/绝缘方式） | 待物料主数据 |
| 下料长度余量（图面尺寸+护套余量+加长量） | 当前=净长度，待 ME 规则 |
| 焊点工艺（处理方式/绝缘方式） | 待工艺给中压端子/超声波/胶带/热缩管 |
| 屏蔽层引线 MC231 归类 | 当前按「屏蔽层引线」，如应为「屏蔽线MC231」改 `material_rules` 即可 |
| 天线/气囊「仅第一行写型号」 | 当前每行都写，正式版按备注总成号分组处理 |

## 13. 常见问题

- **读不了 .xls**：`pip install xlrd`；或把线表另存为 .xlsx。
- **模板不匹配（找不到列）**：检查模板 `header_row` 和列名别名；程序会在表头附近 10 行自动找表头。
- **导出文件被占用**：程序自动改名 `xxx_1.xlsx`，不会覆盖失败。
- **界面卡顿**：转换在后台线程执行，进度条实时显示；大线表也只读一遍 Excel。
- **转换结果和旧版不一致**：`python run_tests.py` 自检口径（862 行/101 组/102 分隔），逐格对比可用「来源追溯」页。


## 14. 开源许可证

本项目采用 **GNU General Public License v3.0 only（GPL-3.0-only）** 开源。

- 许可证全文：[LICENSE](LICENSE) / [COPYING](COPYING)
- 版权与源码说明：[NOTICE](NOTICE)
- 源码仓库：<https://gitee.com/yangchenzhao1/convert-wire-list-to-mbom>

Copyright (C) 2026 Dream

This program is free software: you can redistribute it and/or modify it under
the terms of the GNU General Public License as published by the Free Software
Foundation, version 3 of the License.

This program is distributed in the hope that it will be useful, but WITHOUT
ANY WARRANTY; without even the implied warranty of MERCHANTABILITY or FITNESS
FOR A PARTICULAR PURPOSE. See the GNU General Public License for more details.

如果你分发修改后的 exe，请同时提供对应源码和 GPLv3 许可证文本。
