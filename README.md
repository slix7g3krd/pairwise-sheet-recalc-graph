# pairwise-sheet-recalc-graph

## 领域

应用开发

## 主题

在线表格依赖图重算与协同合并

## 说明

重算按依赖拓扑序提交、公式结果按版本号防回写、协同按单元格级合并。

## 目录

- `web/__init__.py`
- `web/sheetgraph.py`：15 个待实现函数，当前全部抛出 `NotImplementedError`
- `tests/test_sheetgraph.py`：15 个参数化用例
- `conftest.py`：把仓库根目录加入 `sys.path`

## 运行

```bash
python -m pytest -q
```

初始状态：15 个用例全部失败。
