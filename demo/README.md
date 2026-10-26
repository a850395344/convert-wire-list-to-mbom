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
