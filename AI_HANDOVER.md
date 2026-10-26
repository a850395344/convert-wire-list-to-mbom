> 开源协议：GPL-3.0-only；许可证全文见根目录 `LICENSE` / `COPYING`。

> 接手先读 `PROJECT_MAP.md`；本文件保留历史实现记录。

# AI 接手文档（AI_HANDOVER.md）

> **这是给下一个 AI/开发者的入口文档。每次更新代码、打包、发版，必须同步更新本文件。**
> 最后更新：2026-10-25 · 当前版本 **v1.3.12** · 状态：已发布 v1.3.12（Gitee Release）

---

## 0. 30 秒速读

| 项 | 内容 |
| --- | --- |
| 产品 | 「线表转 MBOM」Windows 单机桌面工具（PySide6），把汽车线束「回路表」转成教程版 43 列 MBOM Excel |
| 用户 | 长春捷翼汽车零部件 · 工艺工程师 |
| 仓库 | https://gitee.com/yangchenzhao1/convert-wire-list-to-mbom （公开，master）|
| 发布 | Gitee Release，tag `vX.Y.Z`；资产命名见 §5 |
| 形态 | ①单文件绿色版 `wire2mbom-<ver>.exe` ②目录版 zip ③管理员安装包 ④当前用户安装包 |
| 在线更新 | 单文件版自更新（下载新 exe → 自身复制为更新器 → 替换重启）；目录版走 `Updater.exe` |
| 入口文档 | 本文件；补充见 `README.md`、`CHANGELOG.md`、`DESIGN.md`、`docs/UI设计说明.md` |

## 1. 环境与依赖

- Windows 10/11，Python 3.12（开发机用 DSH 运行时：`C:\Users\85039\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe`）
- 依赖：`pip install -r requirements.txt`（PySide6、openpyxl、xlrd、pandas 可选、pytest）
- 打包：PyInstaller 6.22+；安装包：Inno Setup 6（开发机用便携提取版 `out/InnoSetup_6.2.2/app/ISCC.exe`）
- 测试：`python -m pytest tests -q`（14 项）、`python run_tests.py`（23 项冒烟）

## 2. 目录结构（关键路径）

```
wire2mbom/
├─ run_gui.py                # GUI 入口；含 --selftest / --apply-update 早期分支
├─ run_cli.py                # CLI：convert / templates / check-update / changelog
├─ run_tests.py              # 23 项冒烟
├─ requirements.txt / pyproject.toml / CHANGELOG.md / README.md / DESIGN.md
├─ AI_HANDOVER.md            # 本文件
├─ config/
│  ├─ business_rules.json    # 材料词表、字段别名、分组/聚合/看板/复杂焊点/43列输出样式
│  ├─ templates/f57a_wirelist.json  # 线表模板（header_row=4, 变体列 start_col=20/count=12）
│  ├─ updater.json           # owner/repo/api_base/asset_pattern/asset_exe_pattern
│  └─ updater.local.json     # 令牌（gitignore，打包删除；公开仓库不需要）
├─ src/wire2mbom/
│  ├─ core/reader.py         # .xls/.xlsx 读取、格式嗅探、合并单元格、表头/别名映射
│  ├─ core/transform.py      # 分组：压接点+绞合线连通大组 → 12 配置列集合去重
│  ├─ core/validate.py       # 缺项/警告规则
│  ├─ core/coding.py         # 看板号 W{level}{project}{area}{seq:05d}（地址数据未给→占位+警告）
│  ├─ core/aggregate.py      # 聚合键：材料名称+规格+颜色+下料长度(绞后)+端子1+端子2
│  ├─ core/export.py         # 7 页签 Excel 导出（MBOM/缺项/合压/源数据/物料/追溯/说明）
│  ├─ core/pipeline.py       # 读取→校验→转换→编码→聚合→导出，UI/CLI 共用
│  ├─ storage/               # SQLite（runs/settings/kanban_address）、轮转日志
│  ├─ ui/theme.py            # 设计 tokens（白底 + 绿 #2BA471）+ 全局 QSS
│  ├─ ui/widgets.py          # SVG 图标、卡片、步骤条、Toast、空状态等
│  ├─ ui/main_window.py      # 三栏工作台：图标栏/任务栏/内容区/右栏
│  ├─ ui/app.py              # 入口：闪屏文字更新、主窗口淡入、关闭闪屏
│  ├─ updater/gitee.py       # Release 检查/下载（zip 与单文件 exe 资产）
│  ├─ updater/apply.py       # 单文件更新器（等待旧进程→备份→替换→重启）
│  └─ updater/main.py        # 目录版 Updater.exe（等待→解压覆盖→重启）
├─ packaging/
│  ├─ wire2mbom.spec         # 目录版（onedir）
│  ├─ wire2mbom_onefile.spec # 单文件版（onefile + splash）
│  ├─ updater.spec           # 目录版 Updater.exe
│  ├─ installer/wire2mbom.iss       # 管理员安装包（UAC，Program Files）
│  ├─ installer/wire2mbom_user.iss  # 当前用户安装包（不弹 UAC，%LOCALAPPDATA%）
│  ├─ installer/assets/      # 闪屏图、向导大/小图、app.ico
│  ├─ build_installer.ps1    # 一键：onedir + updater + zip + 两个安装包
│  └─ build_nuitka.ps1
├─ docs/UI设计说明.md        # 视觉方向/语义角色/动效/截图/验收
├─ docs/screens/             # 实际运行截图（证据）
└─ tests/test_core.py
```

## 3. 运行与验证

```powershell
python run_gui.py                      # 开发运行
python run_cli.py convert --src "线表.xls" --out out.xlsx
python -m pytest tests -q              # 9 项
python run_tests.py                    # 23 项冒烟
```

打包版自检（判断"读不了 xls"这类问题最快）：

```bat
wire2mbom.exe --selftest "D:\某线表.xls"
```
弹窗显示读取行数/错误，同时写 `%TEMP%\wire2mbom_selftest.json`。

## 4. 数据与配置位置

| 内容 | 源码运行 | 打包运行 |
| --- | --- | --- |
| 可写配置 | `config/` | `%LOCALAPPDATA%\wire2mbom\config`（首次从内置 config 补齐）|
| SQLite/日志/更新缓存 | `userdata/` | `%LOCALAPPDATA%\wire2mbom\` |
| 内置只读配置 | `config/` | `_MEIPASS/config`（onefile 在临时解压目录）|

## 5. 发版流程（必读）

1. 改版本号：`src/wire2mbom/version.py`、`pyproject.toml`；
2. 更新 `CHANGELOG.md` 与 **本文件**（§0 版本、§7 变更、§8 待办）；
3. 打包：
   - 目录版：`python -m PyInstaller packaging/wire2mbom.spec --noconfirm --clean`
   - 单文件版：`python -m PyInstaller packaging/wire2mbom_onefile.spec --noconfirm --clean`
   - 安装包：`powershell -File packaging\build_installer.ps1`（需 ISCC，或用便携版 ISCC）
4. 组装 Release 资产 **命名必须匹配**：
   - `wire2mbom-<ver>.zip`（目录版，自动更新用，`asset_pattern`）
   - `wire2mbom-<ver>.exe`（**单文件版**，单文件自更新用，`asset_exe_pattern`）
   - `wire2mbom-setup-<ver>.exe` / `wire2mbom-setup-<ver>-user.exe`（可选，安装包）
5. Gitee 建 Release tag `v<ver>`，上传资产；
6. 提交并推送 master + tag；

```powershell
git add -A; git commit -m "..."; git push
git tag -a v1.2.2 -m "v1.2.2 ..."; git push origin v1.2.2
```

> 令牌：公开仓库不需要 token；**不要**把 token 写进仓库/安装包/文档。如需私有仓库，写 `config/updater.local.json`（gitignore，打包脚本删除）。

## 6. 核心业务口径（改逻辑前必看）

- 输出只做**教程版 43 列**（A–AQ）+ 12 个变体列；空值 `-`；分隔行为整行 `-` 且 D 列=图纸日期。
- 压接组 = **焊点 × 配置组**（12 变体列）；通用线复制到每组；覆盖不到的变体立「剩余变体组」。
- **双绞压接线最终分组（v1.3.9）**：
  - 大组：同「压接点（左/右孔位 R/L 的标号）」+ 同「绞合线（TW）」连通，传递闭包；
  - 大组内按 12 个配置列逐列筛出实际有 X 的回路号集合；
  - 回路号集合完全相同的配置合并为一个组，集合不同才是不同组；
  - 同一回路号可在多个配置组重复，每段只保留该组配置的 X；
  - 过桥线不拆端、不单独成组，作为大组普通一行；
  - 物料汇总/下料按回路号去重，跨配置重复不重复计数。
- 屏蔽层引线按 MC；屏蔽线按 MC；天线按备注总成；气囊/铝线按客户号。
- 备注写 "XXX焊点" 的线按压接线归入焊点组（方向 `-`）。
- 聚合键：材料名称+规格+颜色+下料长度(绞后)+端子1+端子2；
- 看板号：导线只做 **1~3 级**；看板4 是“这个配置的”配置级、不属于导线，列保留 `-`，不做；`W{level}{project}{area}{seq:05d}`，project=图纸号[3:8]，area 默认 1；地址数据未给 → 占位码 + `KANBAN_PLACEHOLDER` 警告。
- 配置列（12 个变体）**全空 = 不选**：该线不生成 MBOM 行（工具只读源表，不回写、不补 X）。
- 线径/颜色允许为空（天线/屏蔽层引线等），按 `-` 输出、不告警；备注焊点方向取孔位 R/L，取不到保留 `-`。
- 搭铁点只认上传点位表；搭铁端不填端子型号，端子空不告警。
- 复杂焊点：含双绞压接线/屏蔽线/屏蔽层引线 或 线径≥2.5 → 看板3，否则看板2。
- 基线（v1.3.9）：样例 `8320205FJ1` → 816 线 → **862 输出行**（大组×配置集合复制）/ 106 分隔 / 105 组（双绞 17）/ **1 警告**（只剩看板占位）/ 焊点行 393；物料汇总数量合计 848（按回路号去重）。

## 7. 变更记录（AI 维护）

### v1.3.9（2026-10-26）
- **UI/UX 重构**：冷灰工作台 + 白卡片 + 深黛青；步骤条/上传区/空状态/转换中状态重做；环形进度 + 百分比递增 + 骨架屏；Tab 滑动下划线；窄窗口收起右栏。

### v1.3.8（2026-10-25）
- **双绞压接线最终分组**：先按「压接点 + 绞合线」连通成大组，再按 12 个配置列筛回路号集合，集合相同的配置合并成组；过桥线不拆、不单独成组；
- 样例基线：862 行 / 101 组（双绞 17）/ 106 分隔；物料汇总 848；屏蔽层过桥强制并入同 MC 屏蔽线组；
- 单文件 exe 已重新打包（版本 1.3.8）。

### v1.3.7（2026-10-25）
- **双绞压接线分组修正**：不再只看材料名称；改为「材料名称 + 护套1 + 护套2 + 配置组」，材料名称区分哪两根线双绞，护套1/护套2 区分和谁压接，再按配置拆开；过桥线同规则；样例基线 197 组 / 双绞 108 / 分隔 198 / 过桥 11 组；
- **导入区**：中间虚线区整块可点击/拖拽（不再只能点左侧快捷入口），保留「选择线表文件」按钮；
- **UI 重构**：白色协作工作台、四区布局；转换中三态一致；完成态唯一实心绿导出；右上 43 列/当前位置；看板分组可点选筛表格；设置去开发字段；版本日志用户语言；
- **启动/安装**：闪屏清晰化 + 去假进度条；manifest DPI-aware；exe 版本资源 1.3.7；安装包管理员/当前用户两版。

### v1.3.0（2026-10-25）
- 新增**点位表**（搭铁分组必传）：`core/points.py`（`load_points` / `write_template`），模板两页签「压接线点位（编号/备注）/ 搭铁线点位（编号/备注）」+ 填写说明；
- 作用：识别压接/搭铁点、给备注焊点方向、**逐点指定看板级别 2/3**（优先于自动判据）；不上传则不识别搭铁、不做搭铁分组；
- UI：导入卡片内「点位表（可选）」行，下载模板 / 上传 / 清除；拖入含“点位”的 xlsx 自动识别；路径存 SQLite `points.path`；
- CLI：`--points`；Pipeline 增加 `points=` 参数。

### v1.2.4（2026-10-25）
- 搭铁点只由点位表识别，端子为空不告警；不再按 GB 前缀兜底；搭铁连通大组见 v1.3.12。
- 看板4 明确为“配置级”，不属于导线；导线只看板 1~3；
- 样例只剩 1 条警告（看板占位）。

### v1.2.3（2026-10-25）
- 配置列全空=不选：跳过不生成行，移除 `VAR_EMPTY`；看板4 不生成（仅 1~3）；线径/颜色空不告警；备注焊点方向取孔位 R/L 或 `-`；
- 基线更新：848 行 / 139 组 / 10 警告。

### v1.2.2（2026-10-25）
- 新增**单文件版**（PyInstaller onefile + 启动闪屏），双击即用、无需安装；实测启动到窗口约 1.7s，读表约 1.8s；
- 新增**单文件自更新**：`updater/apply.py` + `--apply-update` + Release 资产 `wire2mbom-<ver>.exe`（`asset_exe_pattern`）；
- 启动闪屏改为**深色玻璃卡 + 绿色光晕 + 线束走线纹理**（`packaging/installer/assets/splash.png`，760×460，整幅深色、不依赖洋红透明），主窗口出现后关闭；
- 兜底：`wire2mbom-<ver>-nosplash.exe`（个别杀软/远程桌面起不来时用）；
- 新增本 AI 接手文档。

### v1.2.1（2026-10-25）
- 修复 .xls 读取兼容：文件头嗅探 OLE2/ZIP/HTML/XML/BIFF；错误提示明确；读取 0 行弹窗；新增 `--selftest`。

### v1.2.0（2026-10-25）
- UI 重塑为白色协作工作台（三栏 + 卡片 + 绿色主色 + 三处动效）；DESIGN.md / 截图 / 安装向导视觉。

## 8. 已知限制 / 坑

- **单文件版启动约 1.7–3 秒**（本机实测 1.7s；杀软/机械盘会更慢）：onefile 每次启动解压到 `%TEMP%`；已用启动闪屏遮住等待。杀软可能首启扫描更慢。
- 单文件更新会下载全量 exe（~100MB+）；失败会保留 `.bak`。
- 本开发机 DSH 沙箱限制子进程写 `%LOCALAPPDATA%`/`%TEMP%`：测试打包版时用 `WIRE2MBOM_DATA=<工作区路径>` 覆盖；用户机器无此限制。
- 安装包在部分公司电脑可能因 UAC/杀软写 `Program Files` 被拒；已提供当前用户安装版与绿色版。
- `pandas` 不打包（默认 openpyxl 引擎）；如需 pandas 引擎请显式加入 spec hiddenimports。
- 看板号地址系统、Jetty 码、下料余量、焊点工艺、天线/气囊"仅第一行写型号"等业务数据仍待客户提供。

## 9. 下一步 TODO（按优先级）

1. 在真实用户机器验收单文件版：启动闪屏、自更新（用 v1.2.3 测试一把替换/回退）；
2. 单文件自更新加 SHA256 校验（Release 附件附校验值或写在 release body）；
3. 表格列宽记忆、行内搜索；深色主题（可选）；
4. 业务数据接入后替换看板占位码（`KanbanCoder` + `kanban_address` 表）；
5. 安装包权限问题跟进用户机器日志（`%TEMP%\Setup Log*.txt`）。

## 10. 文档地图

| 想了解 | 看 |
| --- | --- |
| 怎么用/怎么装/配置 | `README.md` |
| 每个版本改了什么 | `CHANGELOG.md` |
| 视觉为什么这样、tokens/动效 | `DESIGN.md`、`docs/UI设计说明.md` |
| 实际界面样子 | `docs/screens/*.png` |
| 交接/发版/口径 | 本文件 |
| 核心业务逻辑 | `src/wire2mbom/core/*.py` + 本文件 §6 |

---

**更新本文件的强制规则**：任何提交涉及版本号、打包方式、更新机制、目录结构、核心口径、已知限制，都必须同一提交内更新本文件；`AI_HANDOVER.md` 的 §0 与 §7 必须跟版本一致。
