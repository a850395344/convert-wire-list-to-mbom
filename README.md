# Loop Sheet-to-MBOM Conversion Project

[![License: GPL v3](https://img.shields.io/badge/License-GPLv3-blue.svg)](LICENSE)

> **重要声明（2026-12-20 · v1.0.9 起）**：本项目已**正式放弃并停止维护 Windows `.exe` 桌面客户端（PySide6 / PyInstaller）**，主线仓库已全面清理 `.exe` 打包与桌面界面代码，**今后仅保留与维护纯 VBA 表格宏版（`.xlsm`，原生兼容 WPS 表格与 Microsoft Excel）**。  
> 原桌面 `.exe` 最终历史版本归档于 Git Tag `v1.6.2` 及历史提交记录中；Python `src/wire2mbom/core/` 与 `tests/` 仅作为与表格宏 100% 逻辑对等的规则校验与回归测试基准保留。

面向汽车线束工艺工程师的 **纯 VBA 单文件表格宏工具（`.xlsm`）**：导入或粘贴原始**回路表（线表）Excel**（支持 `.xls` / `.xlsx` / `.xlsm`），结合可选 **A/B 双格式 EBOM** 与 **压接/搭铁点位表**，一键生成标准化 **43 列（`A..AQ`）+ 动态配置列** MBOM 工作簿与 6 个校验辅助页，支持多表手动选 Sheet、首页 W1/W2/W3 初始看板顺延递增、过桥拓扑智能分看板以及跨配置去重物料汇总。

- **作者主页**：<https://dream.learnpro.com.cn/project-mbom>
- **Gitee 仓库（国内镜像）**：<https://gitee.com/yangchenzhao1/convert-wire-list-to-mbom>
- **GitHub 仓库（主仓）**：<https://github.com/a850395344/convert-wire-list-to-mbom>
- **定版看板规则文档**：[docs/看板号分配规则.md](docs/看板号分配规则.md)
- **完整版本更新日志**：[CHANGELOG.md](CHANGELOG.md)（工作簿内附静态 `版本日志` 页签）
- **在线更新清单**：[macro/latest.json](macro/latest.json)（Gitee 首选 / GitHub 兜底，手动点击「检查更新」触发）

---

## 一、界面预览（表格宏实机截图）

| 主操作台（W1/W2/W3 初始看板与数据源导入） | MBOM 待核对结果表与助核对辅助页 |
| :---: | :---: |
| ![操作台](docs/screens/01-console.png) | ![MBOM结果](docs/screens/02-mbom-result.png) |

| 粘贴线表（19 固定列 + 动态配置列） | 开源声明与版本日志 |
| :---: | :---: |
| ![粘贴线表](docs/screens/03-paste-wirelist.png) | ![版本日志](docs/screens/04-changelog.png) |

---

## 二、核心功能

- **纯单文件离线运行**：全量业务逻辑与配置规则内置于 `.xlsm` 的 VBA 模块中，打开即用（WPS 表格 / Excel 桌面版启用宏即可），**不依赖 Python、不需安装 exe、不上传图纸数据**。
- **文件导入 + 复制粘贴双入口**：
  - 支持文件选择导入（Win32 原生 Unicode 对话框，规避 WPS 云文档弹窗问题）；多 Sheet 工作簿自动弹窗列出全部工作表并标注推荐项，支持手选并全程复用；
  - 支持将回路表与 EBOM 直接复制到内置 `粘贴线表`、`粘贴EBOM` 页，免另存即可生成；
  - 通用自适应识别表头下移、中英文/括号别名及任意配置列，不写死固定配置数量。
- **双格式 EBOM 自动补全（仅读生产列）**：
  - 同时兼容 **A 型（横向配置矩阵）** 与 **B 型（纵向模块堆叠）** EBOM 导入与粘贴；
  - 按「回路号 → 客户号 → 屏蔽 MC」补全导线 **客户号** 与 **客户号Jetty码**；
  - 自动补全连接器端子/雨塞 Jetty、非搭铁压接点端子/处理方式/Jetty 及绝缘方式；**多焊点过桥线工艺按 `&` 严格顺序全量保留**（如 `A&A`、`- & TM-xxx`）。
- **严谨的分组与排序引擎**：
  - **普通压接 / 双绞压接**：同焊点连通并查集（含过桥线传递），按各配置列回路号集合拆组；双绞组连续排列、合压单线保留真实端子型号（不改写 `siehe`）；
  - **屏蔽线 `MC***` 连通合并**：所有 `屏蔽线MC***` 与 `屏蔽层引线` 作为种子沿压接点多跳并组并按配置集合拆组，保留原「材料名称」；
  - **搭铁连通大组**：严格只认可选上传的点位表（不做 `GB` 前缀兜底），精确匹配搭铁编号。
- **已定版 W1/W2/W3 分级看板与过桥拓扑分码（v1.0.7 ~ v1.0.9）**：
  - 操作台首页填写完整 `W1`/`W2`/`W3` 初始看板，按最终 MBOM 表序十进制字符串进位顺延（任意位数流水不溢出、保前导零）；
  - **过桥拓扑智能分 W2（防双端预压死锁）**：2 焊点相桥取线多侧 SP（同数取行序靠先侧）连同过桥线给 `W2`，另一侧留 `-`；≥3 焊点星形/链式自动识别枢纽 SP（度 `>=2`）留 `-`，各外端叶 SP 连过桥线各自给 `W2`，整组共用一个 `W3`；
  - 详细规则矩阵见 [**《看板号分配规则（定版）》**](docs/看板号分配规则.md)。
- **T09-Y 规则对齐与 EBOM 辅料独立行（v1.1.0 起）**：
  - 仅「1 压接点 + 搭铁点」去掉 `W3`（开线/压接直接带搭铁无需二次作业）；
  - 导出现显 `材料名称` 映射（普通电线→`电线`、`TW` 保留 `TWxxx`，内部排序与分隔行保持规范名不变）；
  - 从 EBOM 自动插入实际用到的 `端子` / `收缩管` / `胶带` 辅料独立行，气囊总成与常规 `TW` 的 `下料长度_绞合前` 写 `需要ME验证后填写`，气囊/天线/总成不开线备注追加 `总成，不开线`；
  - 配置标记统一识别大写 `X`、小写 `x`、数字 `1` 与文本 `"1"`。
- **矩阵MBOM转横版MBOM（v1.1.1 ~ v1.1.5，原「按配置展开提取」）**：
  - 仅在手动点击操作台按钮时触发；支持 `F` 列半截 Jetty 前缀自动拼接、排除 `AR+` 非配置辅助列、跳过分隔/空行、漏标辅料告警、【提取对账】报告及可选「一配置一工作表」拆分；
  - 未生成前默认展示带标准 43 列表头的 `MBOM` 工作表（生成时自动替换为 `<项目名>MBOM待核对`，也可直接粘贴矩阵 MBOM 后执行提取）。
- **双源在线检查更新（v1.1.2+）**：操作台「05 作者主页与开源信息」右上角手动点击 **检查更新**（Gitee raw 首选 → GitHub raw 兜底），旁路下载新版 `.xlsm` 并校验字节数与 `PK` 文件头，失败时自动打开 Release 页。
- **7 页专业核对输出**：`<项目名>MBOM待核对` + `缺项清单` + `合压待确认` + `源数据缺项` + `物料汇总`（物理源行 `_src` 去重计数）+ `来源追溯` + `生成说明`，并保留 `版本日志`。

---

## 三、获取与使用

### 方式 A：直接下载成品 `.xlsm`（推荐现场与工艺使用）

1. 前往 **[作者主页下载页](https://dream.learnpro.com.cn/project-mbom)** 或 **[GitHub](https://github.com/a850395344/convert-wire-list-to-mbom/releases) / [Gitee Releases](https://gitee.com/yangchenzhao1/convert-wire-list-to-mbom/releases)** 下载最新版 `回路表转MBOM_v1.1.8.xlsm`。
2. 用 **Microsoft Excel** 或 **WPS 表格** 打开（如提示启用宏，请选择启用）。
3. 在「操作台」：
   - 点击 **选择线表…** 导入回路表（或将内容粘贴至 `粘贴线表`）；
   - 按需选择 **EBOM**（或粘贴至 `粘贴EBOM`）与 **点位表**（可在操作台点击 `下载点位表模板` 导出空白三页签模板）；
   - 在 `D33:F33`、`G33:I33`、`J33:L33` 填写完整初始 **W1 / W2 / W3** 看板号（如 `W1T09Y1100001`、`W2T09Y1100001`、`W3T09Y1100001`）；
   - 点击 **生成 MBOM**（或 **粘贴线表并生成**）。

### 方式 B：从仓库源码自行构建 `.xlsm`（适合二开与审阅）

本机需具备 Windows 桌面版 Excel 或 WPS（开启「信任对 VBA 工程对象模型的访问」）与 Python 3.10+（仅依赖 `openpyxl` / `pandas` / `xlrd`）：

```powershell
pip install -r requirements.txt
python -X utf8 macro\tools\build_release.py
```

脚本会自动将 `config/*.json` 与版本号同步生成为 `macro/src/mConfig.bas`，绘制深藏青商务风格底表、预置 `MBOM` 43 列表头与「版本日志」，注入全部 17 个 VBA 模块与 10 个 Shape 按钮，最终输出 `macro/dist/回路表转MBOM_v1.1.8.xlsm`。

---

## 四、目录结构

```text
wire2mbom/
├── macro/                          # ★ 唯一正式交付主线：纯 VBA 表格宏源码与构建链
│   ├── src/                        # 17 个 .bas 模块 + ThisWorkbook 启动脚本
│   ├── tools/                      # gen_config_vba / build_console_base / inject_vba / build_release
│   ├── latest.json                 # Gitee / GitHub 双源在线更新清单
│   └── README.md                   # 宏源码模块说明与操作台单元格契约
├── config/                         # 业务规则（business_rules.json）与线表识别模板 JSON
├── docs/
│   ├── 看板号分配规则.md            # ★ v1.0.9 已定版看板分发与过桥拓扑算法规范
│   ├── screens/                    # 表格宏实机界面截图
│   └── demo/                       # 脱敏回归样例与 demo 说明
├── src/wire2mbom/core/             # 与宏 100% 逻辑对称的 Python 无头校验核心（非 .exe）
├── tests/                          # pytest（40 项）双端算法回归测试
├── run_cli.py / run_tests.py       # 无界面核对 CLI 与冒烟测试（23 项）
├── CHANGELOG.md                    # 版本更新日志（构建时自动渲染为工作簿 版本日志 页）
└── LICENSE / COPYING / NOTICE      # GNU GPL-3.0-only 开源许可全文
```

---

## 五、回归验证（开发者 / 规则修改后必跑）

```powershell
python -m pytest tests -v    # 40 项核心与过桥/辅料/更新清单单测
python run_tests.py          # 23 项端到端基线核对（通过 23 / 失败 0）
```

> 注：完整真实线表回归样例涉及客户图纸编号，仅存放于本机工作区并被排除在公开库外；仓库内的合并/过桥/双绞/看板逻辑均已通过全合成用例覆盖（`test_core.py`、`test_press_bridge_nonbds.py`、`test_universal_reader.py`）。

---

## 六、开源协议

本项目基于 **GNU General Public License v3.0 only（GPL-3.0-only）** 协议在 GitHub 与 Gitee 公开开源，详见 [LICENSE](LICENSE)、[COPYING](COPYING) 与 [NOTICE](NOTICE)。

Copyright (C) 2026 Dream
