# 动效说明（供评审）

产品：Windows 桌面工具「线表转 MBOM」，白色协作工作台风格，绿色主色 #2BA471；目标用户是汽车线束工艺工程师。
所有动效受设置里的「界面动效」开关控制，关闭后直接到位（截图 `11-no-motion.png` 为关闭态）。

| 动效 | 触发 | 实现 | 时长 / 缓动 |
|---|---|---|---|
| 首次进入 stagger 淡入 | 主窗口显示 | 侧栏/工作区按阅读顺序依次 opacity 0→1 | 280ms / OutCubic，间隔 50ms，总 <600ms |
| 窗口整体淡入 | 主窗口出现（闪屏关闭后） | windowOpacity 0→1 | 280ms / OutCubic |
| 转换进度 | 转换各阶段 | 进度条数值动画 | 200ms / OutCubic（`anim-progress-*.png`） |
| 数字滚动 | 转换完成 | 行数/组数/错误/警告从 0 滚到目标 | 360ms / OutCubic |
| 标签页切换 | 点击 MBOM/校验/汇总/追溯/日志 | 新页面 opacity 0→1 | 200ms / OutCubic（`anim-tab-0.png` / `anim-tab-130.png`） |
| Toast 提示 | 转换完成/错误/保存模板 | 从右侧滑入 + 淡入，2.8s 后淡出 | 200ms / OutCubic（`anim-toast-in/mid/end.png`） |
| 状态胶囊 | 就绪→转换→完成/失败 | 文本/配色直接切换（无动画） | — |
| 步骤指示器 | 导入→校验→预览→导出 | 当前位置高亮切换 | 无位移动画 |

闪屏（PyInstaller 启动图）：深色玻璃卡 + 绿色光晕 + 线束走线，静态图，主窗口出现后关闭；见 `docs/screens/14-splash.png`。
