# 线表转 MBOM · UI 重构页面级实现

打开 `ui_modern.html` 即可，无需构建、无需联网。

## 演示状态

- 默认：`ui_modern.html`
- 转换中：`ui_modern.html#loading`
- 转换完成：`ui_modern.html#result`
- 深色模式：`ui_modern.html#dark`
- 也可以点右上角圆形按钮切换深/浅色。

## 已实现

- 冷灰 / 深色双主题，Slate 中性色 + 靛蓝强调色；
- 48px 顶栏，状态 Badge 内置旋转 Spinner；
- 步骤条与文件状态彻底分层，文件名省略 + Tooltip；
- Bento 文件卡：格式徽章、文件信息、Ghost 操作组、点位表槽；
- 转换中骨架屏：43 列骨架、进度条、数字百分比、实时日志终端；
- 结果表格：43 列 + 12 配置列，只在表格内部滚动；
- 文件栏固定 38px 高，上传前后不产生布局跳动；
- 按钮 hover 上移 1px / active scale(.98) / disabled 透明度 + 禁止点击；
- Tab 下划线用共享元素滑动；
- 响应式：1240px 以下收起右栏，1040px 以下收起任务栏；
- `prefers-reduced-motion` 下关闭动画。

## 说明

这是页面级前端基线，使用精简现代 CSS + 原生 JS，便于直接评审视觉与交互。
当前 Windows 桌面产品是 PySide6，不能直接加载 React/Tailwind；确认这套视觉后，
需要按相同 tokens 移植到 Qt，或把产品改为 Web 壳。
