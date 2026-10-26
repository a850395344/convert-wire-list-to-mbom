# PROJECT_MAP.md

> 给后续接手的 AI / 开发者的项目地图。
> 当前版本：**v1.3.15**；发布状态：已发布 Gitee Release `v1.3.15`（GPL-3.0-only）。
开源协议：**GPL-3.0-only**（见 `LICENSE` / `COPYING` / `NOTICE`）。
> 项目形态：Windows 单机桌面应用（Python 3.12 + PySide6 + openpyxl/xlrd + SQLite + PyInstaller）。

---

## 0. 先看这里

这是一个把汽车线束「回路表（线表）」转换成「43 列 MBOM / Cutting Plan」的工具。

主流程：

```text
Excel 回路表
  → reader.py 解析模板/变体/记录
  → transform.py 生成 MBOM 行并分组
  → coding.py 发看板号
  → aggregate.py 物料汇总（按回路号去重）
  → export.py 写 43 列 MBOM + 辅助页
```

界面是 PySide6；`prototype/` 里的 HTML 只是视觉原型，不参与正式程序。

### 接手第一件事

```powershell
python -m pytest tests -q       # 18 passed
python run_tests.py             # 23/23
python run_gui.py               # 开发模式启动
```

> `tests` 和 `run_tests.py` 依赖样例文件：
> `C:\Users\85039\Music\8320205FJ1_地板线束总成_回路表.xls`
> 换机器时改测试里的路径，或放一份同结构样例。

---

## 1. 当前业务口径（重要）

### 1.1 基础分组

- 材料分类在 `config/business_rules.json` 的 `material_rules`；
- 压接线 / 双绞压接线 / 屏蔽层引线先按「焊点 × 配置组」展开；
- 双绞压接线大组：
  - 按「孔位 R/L 的标号 + 绞合线 TW」连通；
  - 大组内按 12 个配置列取实际有 X 的回路号集合；
  - 集合完全相同的配置合并；
  - **同一压接点上的单线/压接线也会补进双绞大组**（v1.3.14，例如 BDS904/BDS905 + TW3504）。
- 过桥线不拆端、不单独成组；屏蔽层过桥按 MC 合并；
- 屏蔽线 / 屏蔽层引线按 MC 归组；
  - 屏蔽层引线连到的压接点上的压接线会并入屏蔽组；
  - 这些行的材料类别按 `屏蔽层引线` 输出并连续排列（v1.3.13）。

### 1.2 搭铁连通大组（v1.3.11+）

- **搭铁点只认用户上传的点位表**，不按 `GB` 前缀兜底；
- 搭铁编号精确匹配，`GB08` / `GB08-A` / `GB01-1` / `GB01-2` 是不同节点；
- 从搭铁点出发：
  - 补齐挂在它上面的压接点；
  - 新压接点再补它的线；
  - 连到其他搭铁点继续；
  - 直到没有新点；
- 再按配置列拆分；
- 输出材料类别：`并头搭铁线` / `压接搭铁线` / `搭铁单线`；
- 搭铁点写「焊点代号」，原压接点写「备注」；
- 未上传点位表：不做搭铁分组，基线为 862 行 / 101 组 / 102 分隔。

### 1.3 已知但暂不处理

- **看板号分组仍有问题**，用户明确说“先不处理”。不要在无关改动里动看板规则。
- Qt 界面目前只有浅色主题；`prototype/ui_modern.html` 有深色视觉稿，但正式程序未接深色。
- 正式程序不是 Web；不要直接把 React/Tailwind 代码塞进 exe。

### 1.4 当前基线

| 场景 | 行数 | 组数 | 分隔 | 说明 |
| --- | ---: | ---: | ---: | --- |
| 不上传点位表 | 862 | 101 | 102 | 搭铁不分组 |
| 上传样例搭铁点位表 | 863 | 107 | — | 0 错误 / 1 警告 |

- 物料汇总数量合计：**848**（按回路号去重）。
- `pytest`：**18 passed**；`run_tests.py`：**23/23**。
- exe 自检（不带点位表）：`rows=862 / groups=101 / warnings=10`；
  上传点位表正常使用是 `rows=863 / groups=107 / warnings=1`。

---

## 2. 根目录文件

| 文件/目录 | 作用 |
| --- | --- |
| `PROJECT_MAP.md` | 本文件；给后续 AI 的项目地图 |
| `README.md` | 用户/开发说明、安装/构建入口 |
| `AI_HANDOVER.md` | 历史实现记录、版本沿革、旧规则备注 |
| `DESIGN.md` | UI 设计 tokens（冷灰 + 石墨黑按钮 + 靛蓝强调） |
| `CHANGELOG.md` | 正式版本日志 |
| `CHANGELOG_USER.md` | 面向用户的简短更新 |
| `run_gui.py` | 开发模式启动 GUI |
| `run_cli.py` | 无界面 CLI 转换 |
| `run_tests.py` | 23 项集成回归（业务口径 + 导出） |
| `pyproject.toml` | Python 项目元数据、版本 |
| `requirements.txt` | 运行依赖 |
| `LICENSE` / `COPYING` | GNU GPL v3.0 only 官方全文 |
| `NOTICE` | 版权、许可证与源码地址声明 |
| `启动_线表转MBOM.bat` | 把 exe 复制到 `%LOCALAPPDATA%\wire2mbom` 后启动 |
| `.gitignore` | 忽略 `out/ build/ dist/ userdata/ config/updater.local.json` 等 |

### 生成的目录（一般不提交）

- `dist/`：PyInstaller 产物；
- `build/`：PyInstaller 中间文件；
- `out/`：临时截图、调试、导出；
- `userdata/`：本地 SQLite / 日志；
- `__pycache__/`、`.pytest_cache/`。

---

## 3. 源码目录 `src/wire2mbom/`

| 文件 | 作用 |
| --- | --- |
| `version.py` | `__version__` / `APP_TITLE`；发版先改这里 |
| `respath.py` | 兼容开发目录和 PyInstaller 冻结目录的资源路径 |
| `cli.py` | CLI 入口、selftest 参数 |
| `config/loader.py` | 读取 `config/business_rules.json`、模板、目录；`_deep_fill` 默认值合并 |

### 3.1 `core/`（核心业务，不依赖 UI）

| 文件 | 作用 |
| --- | --- |
| `models.py` | `WireRecord` / `ConvertResult` / `Issue` |
| `reader.py` | 读 Excel、识别表头、字段别名、变体列、`pattern`、R/L |
| `rules.py` | 材料分类、颜色、线径、焊点判断、类别工具 |
| `transform.py` | **主转换/分组**：`build_rows`、焊点展开、双绞大组、双绞压接点补齐、屏蔽 MC、排序 |
| `ground.py` | 搭铁连通大组：点位表搭铁点 → 压接点闭环 → 配置拆分；`apply_ground_grouping` |
| `points.py` | 点位表读取/模板生成；搭铁编号只来自表；单页签必须有类型列或可识别页签名 |
| `coding.py` | 看板号 1~3（当前看板分组仍有已知问题，暂不处理） |
| `aggregate.py` | 相同物料聚合，`_dup` 行跳过 |
| `validate.py` | 校验：必填、空端子、焊点方向、回路号重复等 |
| `pipeline.py` | 读取 → 转换 → 合压 → 看板 → 汇总 → 校验 → 导出 |
| `export.py` | 43 列 MBOM + 缺项清单 + 合压待确认 + 源数据缺项 + 物料汇总 + 来源追溯 + 口径说明 |

### 3.2 `storage/`

| 文件 | 作用 |
| --- | --- |
| `db.py` | SQLite：历史、问题、设置、模板、看板地址；`kanban_map()` 供转换线程一次载入 |
| `logging_setup.py` | 日志初始化 |

### 3.3 `ui/`

| 文件 | 作用 |
| --- | --- |
| `app.py` | QApplication、主题、主窗口启动 |
| `main_window.py` | 主界面：导入卡片、步骤条、预览 tabs、右栏、模板选择、点位表、转换/导出 |
| `theme.py` | `Tokens` + QSS；颜色/圆角/字体集中在这里 |
| `widgets.py` | Card / DropZone / StepTrail / LoadingState / TableSkeleton / SlidingTabBar / TemplatePicker / Toast 等 |
| `animations.py` | 单级动效封装（窗口淡入、fade_in 等） |
| `worker.py` | 转换线程 / 导出线程 |
| `models.py` | 表格模型 |
| `settings_dialog.py` | 设置页 |
| `changelog_dialog.py` | 版本日志窗口 |

### 3.4 `updater/`

| 文件 | 作用 |
| --- | --- |
| `gitee.py` | Gitee Release 检查/下载；失败日志已降为 info |
| `main.py` / `__main__.py` | 更新器入口 |
| `apply.py` | 更新包应用/替换 |

---

## 4. 配置 `config/`

| 文件 | 作用 |
| --- | --- |
| `business_rules.json` | **业务规则源**：材料规则、分组类别、`ground_grouping`、校验、看板、MBOM 43 列、样式 |
| `updater.json` | 公开更新配置（owner/repo/asset 名） |
| `updater.local.json` | 私有 token；`.gitignore` 忽略，**不要提交** |

`business_rules.json` 重点字段：

- `material_rules`：源记录 → 材料名称；
- `weld_categories` / `grouped_categories`：哪些类别发看板/参与分组；
- `ground_grouping`：`enabled`、`scope_categories`、搭铁材料类别；
- `validation`：必填、端子空、搭铁/压接端豁免；
- `kanban`：看板号编码规则；
- `mbom_output.columns`：43 列 + 12 个变体列。

---

## 5. 测试与验收

| 文件/目录 | 作用 |
| --- | --- |
| `tests/test_core.py` | 18 个 pytest：读数、分组、搭铁、屏蔽、双绞压接点、看板、聚合、导出 |
| `run_tests.py` | 23 项集成检查，输出“通过/失败” |
| `tools/gui_smoke.py` | GUI 冒烟 |
| `docs/review/` | 不同版本 UI 截图 |
| `docs/screens/` | 历史截图 |

### 改业务逻辑后的最低检查

```powershell
python -m pytest tests -q
python run_tests.py
```

如果分组变化，必须同步更新：

- `tests/test_core.py` 的行数/组数/断言；
- `run_tests.py` 的组数/类别断言；
- `README.md`、`PROJECT_MAP.md`、`AI_HANDOVER.md` 的基线数字；
- `CHANGELOG.md` / `CHANGELOG_USER.md`。

---

## 6. 打包与发版

### PyInstaller

```powershell
python -m PyInstaller packaging\wire2mbom_onefile.spec --noconfirm --clean
```

产物：`dist\wire2mbom.exe`。

**注意：** PyInstaller onefile 在含中文的工程路径下可能报
`Could not create temporary directory!`。发布时复制到纯英文路径，例如：

```text
C:\wire2mbom\wire2mbom.exe
```

### 版本号要同步改

- `src/wire2mbom/version.py`
- `packaging/version_info.txt`
- `pyproject.toml`
- `CHANGELOG.md` / `CHANGELOG_USER.md`

### Gitee Release

- 仓库：`yangchenzhao1/convert-wire-list-to-mbom`
- 资产命名：`wire2mbom-{version}.exe` / `.zip`
- token 不写在仓库，使用本机 git credential（`git credential fill` 可读取）；
- 发布后检查 release assets HTTP 200。

---

## 7. Demo 与原型

| 路径 | 作用 |
| --- | --- |
| `docs/demo/搭铁Demo_MBOM_标准模板.xlsx` | 正式 43 列 MBOM 的搭铁连通 Demo |
| `docs/demo/搭铁Demo_点位表.xlsx` | Demo 用点位表（模拟用户上传） |
| `demo/ground_closure_mbom_demo.py` | 用正式 Pipeline 生成上述 Demo |
| `demo/README.md` | Demo 口径/运行方式 |
| `prototype/ui_modern.html` | 早期 Web 视觉原型（仅评审，不参与 exe） |
| `prototype/README.md` | 原型说明 |

> 正式界面是 PySide6；不要把 `prototype/` 当成运行时代码。

---

## 8. 容易踩的坑

1. **搭铁不要按前缀兜底。** 只认点位表；`GB08` 和 `GB08-A` 不能按 `-` 前缀合并。
2. **点位表是搭铁分组的输入。** 没有点位表时不要偷偷按 `GB` 识别。
3. **双绞大组要吸收同一压接点上的单线/压接线**，否则会出现“最后两行双绞线单独放”。
4. **屏蔽层引线延伸到的压接线必须并回屏蔽组**，且排序/导出按组类别走，否则会被材料分类拆开。
5. 跨配置复制行有 `_dup`，物料汇总会跳过；改分组时别把唯一行误标 `_dup`。
6. `export.py` 的分隔依据是 `group_key`，不是单纯材料名称；改分组键后检查分隔行数量。
7. GUI 转换线程中不要直接逐条查 SQLite 看板地址，用 `db.kanban_map()`。
8. 退出时不要弹“检查更新线程未结束”的阻塞框；当前已短等/终止。
9. 测试里的样例路径是机器相关的，换机器要改。
10. 看板分组有已知问题，用户要求暂不处理；不要顺手改看板规则。

---

## 9. 下一步可以做什么（优先级由用户定）

- 修复看板分组问题（用户暂缓）；
- 真正接入 Qt 深色主题（目前只有原型）；
- 把 `PROJECT_MAP.md` 的基线数字与 `README` 保持同步；
- 给搭铁/屏蔽/双绞压接增加更多合成样例，防回归。

---

## 10. 发布记录

- v1.3.15：GPL-3.0-only 开源许可；无业务逻辑变更
- v1.3.14：双绞压接点补齐（BDS904/905 + TW3504）；基线 862/101/102；
- v1.3.13：屏蔽层引线与延伸压接线连续排列；
- v1.3.12：屏蔽层引线压接线并入屏蔽组；
- v1.3.11：搭铁连通大组，点位表精确匹配；
- v1.3.10：线表文件选择改用系统原生窗口；
- v1.3.9：现代工作台 UI / Bento / 43 列骨架屏。
