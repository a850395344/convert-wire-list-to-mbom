# 搭铁连通大组 Demo

## 文件

- `docs/demo/搭铁Demo_点位表.xlsx`
  - 样例点位表，模拟用户上传的「搭铁线点位」
  - 搭铁编号：GB01-1、GB01-2、GB03、GB04、GB05、GB061、GB062、GB07、
    GB08、GB08-A、GB09、GB10、GB11_A、GB11_B、GB12、GB131、GB132、GB14
- `docs/demo/搭铁Demo_MBOM_标准模板.xlsx`
  - 正式 43 列 MBOM 模板输出
  - 页签：MBOM / 缺项清单 / 合压待确认 / 源数据缺项 / 物料汇总 /
    来源追溯 / 口径说明

## 生成

```powershell
python demo/ground_closure_mbom_demo.py
# 或
python demo/ground_closure_mbom_demo.py --points docs/demo/搭铁Demo_点位表.xlsx
```

## 口径

- 搭铁点只认用户上传的点位表，不按 `GB` 前缀兜底；
- 从搭铁点出发，补齐相连压接点及其线，直到没有新的；
- 大组形成后按 12 个配置列的回路号集合拆分；
- `GB08` 和 `GB08-A` 是不同节点，只有通过共同压接点实际连通才进入同一组；
- 搭铁大组材料名称：`并头搭铁线` / `压接搭铁线` / `搭铁单线`；
- 搭铁点写在 `焊点代号`，原压接点写入 `备注`；
- 跨配置复制行在汇总时按回路号去重。

## 回归

- 未上传点位表：862 行 / 101 组 / 102 分隔；
- 上传样例点位表：863 行 / 107 组，0 错误 / 1 警告；
- `pytest 18 passed`，`run_tests 23/23`。

## EBOM 补全 Demo

当线表只有压接点、没有压接端端子/雨塞/焊点工艺时，用 EBOM 生产列补齐：

```powershell
python demo/ebom_fill_demo.py
```

输出：

- `docs/demo/8320231FJ1_EBOM填充_MBOM模板_交付版.xlsx`
- `docs/demo/8320231FJ1_EBOM匹配报告_交付版.xlsx`

查找口径：

- 压接/搭铁端：`护套1/2` → EBOM `图纸号/Drawing ID`，找 `材料名称/Part Name = 端子` 行；
  `端子1/2 = SPN(生产)`，`端子1/2Jetty码 = Jetty No.(生产)`；
- 连接器端已有端子：`(护套, 端子型号)` 匹配 EBOM `端子` 行，只补 Jetty；
- 雨塞：`(护套, 雨塞型号)` 匹配 EBOM `防水塞` 行，补 Jetty；
- 焊点工艺：`孔位=R/L`（或 GB 搭铁端）→ `护套` → EBOM `收缩管`/`胶带` 行；
  `处理方式 = 压接点端子 SPN(生产)`，`处理方式Jetty码 = 压接点端子 Jetty No.(生产)`；
  `绝缘方式 = 胶带/收缩管/空（不写端子或 SPN）`，`绝缘方式Jetty码 = 胶带/收缩管 Jetty No.(生产)`；
- 找不到不猜，写进匹配报告。
