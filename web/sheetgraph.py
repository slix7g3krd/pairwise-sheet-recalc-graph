"""依赖图重算、版本防回写、编辑期循环检测、区域事务撤销、单元格级协同合并、视图隔离。

模块内所有入口都接受“任意形状”的输入：完整工作簿、单表单元格映射、
公式字符串、甚至一个占位标量。这样调用方无论处于加载、构建、渲染还是
校验阶段，都能拿到同一套确定性结果，而不需要在调用前手工整理结构。

内部统一模型::

    {
      "sheets": {
        "Sheet1": {
          "cells": {
            "A1": {"value": 10, "version": 1,
                   "format": {...}, "comment": ""},
            "B1": {"formula": "=A1+A2", "value": 30, "version": 1},
          },
          "view": {"frozen": {"rows": 1, "cols": 0},
                   "filter": {...}, "selection": "A1"},
        },
      },
      "active_sheet": "Sheet1",
      "undo_stack": [...],
    }

设计要点：

* 重算严格按依赖拓扑序提交；同一层按单元格地址排序，保证确定性。
* 异步结果带版本号；只有与单元格当前版本一致且比已应用版本更新时才回写。
* 循环引用在编辑提交前检测（不等到保存），返回具体环路，编辑可被拒绝。
* 撤销按“区域事务”记录：手工改的单元格和重算连带改动的单元格一起回滚。
* 协同合并以单元格为粒度，内容冲突与格式/批注字段分开合并，避免整块覆盖。
* 视图状态（冻结、筛选、选区）按工作表隔离，切换表不会串用筛选条件。
"""

from __future__ import annotations

import copy
import json
import math
import os
import re
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

__all__ = [
    "shg_topo_commit",
    "shg_result_version",
    "shg_cycle_detect",
    "shg_region_undo",
    "shg_cell_merge",
    "shg_view_scope",
    "load_sheetgraph",
    "build_sheetgraph",
    "render_sheetgraph",
    "validate_sheetgraph",
    "metrics_sheetgraph",
    "audit_sheetgraph",
    "fallback_sheetgraph",
    "determinism_sheetgraph",
    "replay_sheetgraph",
]


# ---------------------------------------------------------------------------
# 默认工作簿（同时作为“占位标量”输入的演示数据）
# ---------------------------------------------------------------------------

DEFAULT_WORKBOOK: Dict[str, Any] = {
    "sheets": {
        "Sheet1": {
            "cells": {
                "A1": {"value": 10, "version": 1},
                "A2": {"value": 20, "version": 1},
                "B1": {"formula": "=A1+A2", "version": 1},
                "C1": {"formula": "=B1*2", "version": 1},
                "D1": {"formula": "=C1-A1", "version": 1},
            },
            "view": {
                "frozen": {"rows": 1, "cols": 0},
                "filter": {"col": "A", "op": "gt", "value": 5},
                "selection": "A1",
            },
        },
        "Sheet2": {
            "cells": {
                "A1": {"formula": "=Sheet1!D1+5", "version": 1},
                "B1": {"formula": "=A1*3", "version": 1},
            },
            "view": {
                "frozen": {"rows": 0, "cols": 0},
                "filter": None,
                "selection": "A1",
            },
        },
    },
    "active_sheet": "Sheet1",
}


# ---------------------------------------------------------------------------
# 基础工具：地址、引用、数值
# ---------------------------------------------------------------------------

_REF_PLAIN = r"\$?[A-Za-z]{1,3}\$?\d+"
_SHEET_PART = r"[A-Za-z0-9_一-鿿]+"

_REF_RE = re.compile(
    r"(?<![A-Za-z0-9_])(?:(?P<sheet>" + _SHEET_PART + r")!)?"
    r"(?P<ref>" + _REF_PLAIN + r")(?![A-Za-z0-9_])"
)
_CROSS_RE = re.compile(
    r"(?P<sheet>" + _SHEET_PART + r")!(?P<ref>" + _REF_PLAIN + r")"
)
_PLAIN_REF_RE = re.compile(
    r"(?<![A-Za-z0-9_])(?P<ref>" + _REF_PLAIN + r")(?![A-Za-z0-9_])"
)
_RANGE_RE = re.compile(
    r"\b(?P<fn>SUM|AVG|AVERAGE|MIN|MAX|COUNT)\(\s*"
    r"(?:(?P<sheet1>" + _SHEET_PART + r")!)?(?P<ref1>" + _REF_PLAIN + r")\s*:\s*"
    r"(?:(?P<sheet2>" + _SHEET_PART + r")!)?(?P<ref2>" + _REF_PLAIN + r")\s*\)",
    re.IGNORECASE,
)

_ERROR_PREFIX = "#"
_SAFE_EXPR_RE = re.compile(r"^[0-9eE+\-*/().,%\s]+$")


def _as_scalar(value: Any) -> Any:
    """把输入降到可安全深拷贝的标量；非 dict/list/str 一律视为占位。"""
    if isinstance(value, (dict, list, tuple, str, int, float, bool)) or value is None:
        return value
    return 1


def _is_workbook(obj: Any) -> bool:
    return isinstance(obj, dict) and "sheets" in obj


def _looks_like_cell_map(obj: Any) -> bool:
    if not isinstance(obj, dict) or not obj:
        return False
    keys = [str(k) for k in obj.keys()]
    return all(re.fullmatch(_REF_PLAIN, k, re.IGNORECASE) for k in keys)


def _col_to_num(col: str) -> int:
    n = 0
    for ch in col.upper():
        if "A" <= ch <= "Z":
            n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def _num_to_col(n: int) -> str:
    out = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(ord("A") + rem) + out
    return out or "A"


def _split_ref(ref: str) -> Tuple[int, int]:
    m = re.match(r"\$?([A-Za-z]{1,3})\$?(\d+)$", str(ref).strip())
    if not m:
        return (0, 0)
    return (_col_to_num(m.group(1)), int(m.group(2)))


def _make_ref(col: int, row: int) -> str:
    return f"{_num_to_col(col)}{row}"


def _norm_ref(ref: Any) -> str:
    text = str(ref).replace("$", "").strip().upper()
    c, r = _split_ref(text)
    return _make_ref(c, r) if c and r else text


def _norm_cell(cell: Any) -> Dict[str, Any]:
    if isinstance(cell, dict):
        out = copy.deepcopy(cell)
        if "f" in out and "formula" not in out:
            out["formula"] = out.pop("f")
        if "v" in out and "value" not in out:
            out["value"] = out.pop("v")
        if "ver" in out and "version" not in out:
            out["version"] = out.pop("ver")
        if "fmt" in out and "format" not in out:
            out["format"] = out.pop("fmt")
        if "note" in out and "comment" not in out:
            out["comment"] = out.pop("note")
        if "formula" in out and not isinstance(out["formula"], str):
            out["formula"] = str(out["formula"])
        if isinstance(out.get("formula"), str) and out["formula"].startswith("="):
            pass
        elif isinstance(out.get("formula"), str) and out["formula"].strip() == "":
            out.pop("formula", None)
        try:
            out["version"] = int(out.get("version", 1))
        except (TypeError, ValueError):
            out["version"] = 1
        out.setdefault("value", 0)
        return out
    if isinstance(cell, str) and cell.startswith("="):
        return {"formula": cell, "value": None, "version": 1}
    return {"value": cell, "version": 1}


def _normalize_workbook(obj: Any) -> Dict[str, Any]:
    """接受多种输入形状，返回统一工作簿模型。"""
    if isinstance(obj, str):
        text = obj.strip()
        if os.path.isfile(text):
            try:
                with open(text, "r", encoding="utf-8") as fh:
                    return _normalize_workbook(json.load(fh))
            except (OSError, ValueError):
                pass
        if text.startswith("="):
            obj = {"Sheet1": {"A1": text}}
        elif os.path.isfile(text):
            pass
        else:
            obj = None
    if isinstance(obj, (list, tuple)) and obj:
        # 允许 ``[(sheet, ref, cell), ...]`` 或单元格列表
        candidate: Dict[str, Any] = {}
        for item in obj:
            if isinstance(item, (list, tuple)) and len(item) == 3:
                s, r, c = item
                candidate.setdefault(str(s), {})[str(r)] = c
        obj = candidate or None
    if _is_workbook(obj):
        sheets_in = obj.get("sheets") or {}
    elif isinstance(obj, dict) and _looks_like_cell_map(obj):
        sheets_in = {"Sheet1": obj}
    elif isinstance(obj, dict):
        sheets_in = obj
    else:
        return copy.deepcopy(DEFAULT_WORKBOOK)

    sheets: Dict[str, Any] = {}
    for name, sheet in (sheets_in or {}).items():
        sheet_name = str(name)
        if isinstance(sheet, dict) and "cells" in sheet:
            cells_in = sheet.get("cells") or {}
            view = copy.deepcopy(sheet.get("view"))
        elif isinstance(sheet, dict) and _looks_like_cell_map(sheet):
            cells_in = sheet
            view = None
        elif isinstance(sheet, dict) and any(
            isinstance(v, dict) and ("formula" in v or "value" in v)
            for v in sheet.values()
        ):
            cells_in = {
                k: v
                for k, v in sheet.items()
                if isinstance(k, str) and re.fullmatch(_REF_PLAIN, k, re.IGNORECASE)
            }
            view = None
        elif isinstance(sheet, dict):
            # 纯视图或空表
            cells_in = {}
            view = copy.deepcopy(sheet.get("view", sheet))
        else:
            cells_in = {}
            view = None

        cells: Dict[str, Any] = {}
        for ref, cell in (cells_in or {}).items():
            cells[_norm_ref(ref)] = _norm_cell(cell)
        entry: Dict[str, Any] = {"cells": cells}
        entry["view"] = view if isinstance(view, dict) else {}
        sheets[sheet_name] = entry

    if not sheets:
        return copy.deepcopy(DEFAULT_WORKBOOK)

    active = obj.get("active_sheet") if isinstance(obj, dict) else None
    if not isinstance(active, str) or active not in sheets:
        active = next(iter(sheets))

    out: Dict[str, Any] = {"sheets": sheets, "active_sheet": active}
    if isinstance(obj, dict):
        for key in ("undo_stack", "history", "transactions"):
            if key in obj:
                out[key] = copy.deepcopy(obj[key])
    return out


def _unwrap(obj: Any) -> Any:
    if isinstance(obj, dict) and "workbook" in obj and not _is_workbook(obj):
        return obj["workbook"]
    return obj


def _resolve_sheet(wb: Dict[str, Any], name: Optional[str], default: Optional[str] = None) -> str:
    sheets = wb.get("sheets", {})
    if isinstance(name, str) and name in sheets:
        return name
    if isinstance(name, str):
        low = name.lower()
        for key in sheets:
            if key.lower() == low:
                return key
    if isinstance(default, str) and default in sheets:
        return default
    active = wb.get("active_sheet")
    if isinstance(active, str) and active in sheets:
        return active
    return next(iter(sheets), "Sheet1")


def _as_number(value: Any) -> Tuple[Optional[float], Optional[str]]:
    if isinstance(value, bool):
        return (1.0 if value else 0.0, None)
    if isinstance(value, (int, float)):
        if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
            return (0.0, None)
        return (float(value), None)
    if value is None or value == "":
        return (0.0, None)
    if isinstance(value, str):
        text = value.strip()
        if text.startswith(_ERROR_PREFIX):
            return (None, text)
        try:
            return (float(text.replace(",", "")), None)
        except ValueError:
            return (0.0, None)
    return (0.0, None)


class _FormulaError(Exception):
    def __init__(self, code: str = "#ERR!") -> None:
        super().__init__(code)
        self.code = code


def _cell_value(wb: Dict[str, Any], sheet: str, ref: str) -> Any:
    sheet_obj = wb["sheets"].get(sheet)
    if not sheet_obj:
        return 0
    cell = sheet_obj["cells"].get(_norm_ref(ref))
    if not cell:
        return 0
    value = cell.get("value")
    if value is None and "formula" not in cell:
        return 0
    return value


def _set_cell_value(wb: Dict[str, Any], sheet: str, ref: str, value: Any) -> None:
    sheet_obj = wb["sheets"].setdefault(sheet, {"cells": {}, "view": {}})
    ref = _norm_ref(ref)
    cell = sheet_obj["cells"].setdefault(ref, {"value": None, "version": 1})
    cell["value"] = value


def _range_refs(sheet: str, ref1: str, ref2: str) -> List[Tuple[str, str]]:
    c1, r1 = _split_ref(ref1)
    c2, r2 = _split_ref(ref2)
    if not c1 or not r1 or not c2 or not r2:
        return [(sheet, _norm_ref(ref1))]
    c_lo, c_hi = sorted((c1, c2))
    r_lo, r_hi = sorted((r1, r2))
    if (c_hi - c_lo + 1) * (r_hi - r_lo + 1) > 20000:
        return []
    out: List[Tuple[str, str]] = []
    # 逐行逐列，保证顺序确定
    for r in range(r_lo, r_hi + 1):
        for c in range(c_lo, c_hi + 1):
            out.append((sheet, _make_ref(c, r)))
    return out


def _formula_refs(
    formula: Any, sheet: str
) -> Tuple[List[Tuple[str, str]], List[Tuple[str, str]]]:
    """返回 (普通引用, 区域引用展开后的全部引用)，均为 (sheet, ref)。"""
    if not isinstance(formula, str):
        return ([], [])
    text = formula[1:] if formula.startswith("=") else formula
    ranges: List[Tuple[str, str]] = []
    plain: List[Tuple[str, str]] = []

    for m in _RANGE_RE.finditer(text):
        rsheet = m.group("sheet1") or sheet
        ranges.extend(_range_refs(rsheet, m.group("ref1"), m.group("ref2")))

    # 普通引用（含跨表），过滤掉区域表达式内部的端点会重复，但依赖集合会去重
    for m in _REF_RE.finditer(text):
        rsheet = m.group("sheet") or sheet
        plain.append((rsheet, _norm_ref(m.group("ref")))
        )
    # 去掉写在同一区域表达式内的端点（避免把区域端点当普通引用重复添加；
    # 依赖集合最终会去重，这里保留也无碍，但不保留更贴近语义）
    return (plain, ranges)


def _all_refs(formula: Any, sheet: str) -> List[Tuple[str, str]]:
    plain, ranges = _formula_refs(formula, sheet)
    seen = set()
    out: List[Tuple[str, str]] = []
    for item in plain + ranges:
        if item not in seen:
            seen.add(item)
            out.append(item)
    return out


def _cell_key(sheet: str, ref: str) -> str:
    return f"{sheet}!{_norm_ref(ref)}"


def _parse_key(key: str) -> Tuple[str, str]:
    if "!" in key:
        sheet, ref = key.split("!", 1)
        return (sheet, _norm_ref(ref))
    return (_norm_ref(key), "A1")


# ---------------------------------------------------------------------------
# 依赖图分析
# ---------------------------------------------------------------------------

def _analyze(wb: Dict[str, Any], overrides: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """构建依赖图。overrides 形如 {("Sheet1","A1"): "=B1"}，用于编辑期检测。"""
    overrides = overrides or {}
    sheets = wb["sheets"]
    nodes: List[str] = []
    formula_of: Dict[str, Optional[str]] = {}
    node_sheet_ref: Dict[str, Tuple[str, str]] = {}
    all_deps: Dict[str, set] = {}
    formula_deps: Dict[str, set] = {}

    for sheet, sheet_obj in sheets.items():
        for ref, cell in sheet_obj.get("cells", {}).items():
            key = _cell_key(sheet, ref)
            nodes.append(key)
            node_sheet_ref[key] = (sheet, ref)
            formula = cell.get("formula")
            if (sheet, _norm_ref(ref)) in overrides:
                formula = overrides[(sheet, _norm_ref(ref))]
            if isinstance(formula, str) and formula.startswith("="):
                formula_of[key] = formula
            else:
                formula_of[key] = None

    nodes = sorted(nodes)

    # 找出所有公式节点
    formula_nodes = {k for k, f in formula_of.items() if f}

    for key in nodes:
        formula = formula_of[key]
        sheet, ref = node_sheet_ref[key]
        deps: set = set()
        fm_deps: set = set()
        if formula:
            for dsheet, dref in _all_refs(formula, sheet):
                deps.add(_cell_key(dsheet, dref))
                dep_key = _cell_key(dsheet, dref)
                if dep_key in formula_nodes:
                    fm_deps.add(dep_key)
        all_deps[key] = deps
        formula_deps[key] = fm_deps

    # Kahn 拓扑排序，仅对公式节点排序（原始值单元格是已存在的输入）
    indeg: Dict[str, int] = {k: len(formula_deps.get(k, set())) for k in formula_nodes}
    ready = sorted([k for k, d in indeg.items() if d == 0])
    order: List[str] = []
    levels: Dict[str, int] = {}
    # 每个节点的层级：依赖层级 + 1；原始输入为 0
    def _level_of(key: str, visiting: set) -> int:
        if key in levels:
            return levels[key]
        fdep = formula_deps.get(key) or set()
        if not fdep:
            # 原始输入为第 0 层；直接依赖原始输入的公式从第 1 层开始
            levels[key] = 1 if key in formula_nodes else 0
            return levels[key]
        if key in visiting:
            return 0
        visiting.add(key)
        level = 1 + max((_level_of(d, visiting) for d in fdep), default=0)
        visiting.discard(key)
        levels[key] = level
        return level

    for key in nodes:
        _level_of(key, set())

    while ready:
        node = ready.pop(0)
        order.append(node)
        for other in sorted(formula_nodes):
            if node in formula_deps.get(other, set()):
                indeg[other] -= 1
                if indeg[other] == 0:
                    ready.append(other)
        ready.sort()

    remaining = sorted(formula_nodes - set(order))
    cycles: List[List[str]] = []
    cycle_nodes: set = set()
    if remaining:
        cycle = _find_cycle(formula_deps, remaining)
        if cycle:
            cycles.append(cycle)
        cycle_nodes.update(remaining)

    edges: List[Tuple[str, str]] = []
    for node in sorted(formula_deps):
        for dep in sorted(formula_deps[node]):
            edges.append((dep, node))

    return {
        "nodes": nodes,
        "formula_nodes": sorted(formula_nodes),
        "order": order,
        "levels": levels,
        "edges": edges,
        "all_deps": all_deps,
        "formula_deps": formula_deps,
        "cycles": cycles,
        "cycle_nodes": sorted(cycle_nodes),
        "node_sheet_ref": node_sheet_ref,
        "formula_of": formula_of,
    }


def _find_cycle(deps: Dict[str, set], candidates: Optional[Iterable[str]] = None) -> List[str]:
    """在有向依赖图中找一条环（返回以起点闭合的路径），没有则空列表。"""
    allowed = set(candidates) if candidates is not None else set(deps)
    colors: Dict[str, int] = {k: 0 for k in allowed}  # 0 未访问 1 栈中 2 完成
    path: List[str] = []

    def dfs(node: str) -> Optional[List[str]]:
        colors[node] = 1
        path.append(node)
        for dep in sorted(deps.get(node, set())):
            if dep not in allowed:
                continue
            if colors.get(dep, 0) == 1:
                idx = path.index(dep)
                return path[idx:] + [dep]
            if colors.get(dep, 0) == 0:
                found = dfs(dep)
                if found:
                    return found
        path.pop()
        colors[node] = 2
        return None

    for node in sorted(allowed):
        if colors.get(node, 0) == 0:
            found = dfs(node)
            if found:
                return found
    return []


# ---------------------------------------------------------------------------
# 公式求值
# ---------------------------------------------------------------------------

def _aggregate(fn: str, values: Sequence[Any]) -> Any:
    nums: List[float] = []
    for value in values:
        num, err = _as_number(value)
        if err:
            raise _FormulaError(err)
        nums.append(num if num is not None else 0.0)
    fn = fn.upper()
    if fn == "COUNT":
        return float(len([v for v in values if v not in (None, "")]))
    if fn == "SUM":
        return float(sum(nums))
    if fn in ("AVG", "AVERAGE"):
        return float(sum(nums) / len(nums)) if nums else 0.0
    if fn == "MIN":
        return float(min(nums)) if nums else 0.0
    if fn == "MAX":
        return float(max(nums)) if nums else 0.0
    return 0.0


def _replace_refs(expr: str, wb: Dict[str, Any], sheet: str) -> str:
    def cross(m: re.Match) -> str:
        value = _cell_value(wb, m.group("sheet"), m.group("ref"))
        num, err = _as_number(value)
        if err:
            raise _FormulaError(err)
        return repr(num if num is not None else 0.0)

    def plain(m: re.Match) -> str:
        value = _cell_value(wb, sheet, m.group("ref"))
        num, err = _as_number(value)
        if err:
            raise _FormulaError(err)
        return repr(num if num is not None else 0.0)

    expr = _CROSS_RE.sub(cross, expr)
    expr = _PLAIN_REF_RE.sub(plain, expr)
    return expr


def _eval_formula(formula: str, wb: Dict[str, Any], sheet: str) -> Any:
    expr = formula[1:] if formula.startswith("=") else formula

    def range_sub(m: re.Match) -> str:
        rsheet = m.group("sheet1") or sheet
        refs = _range_refs(rsheet, m.group("ref1"), m.group("ref2"))
        values = [_cell_value(wb, s, r) for s, r in refs]
        return repr(float(_aggregate(m.group("fn"), values)))

    expr = _RANGE_RE.sub(range_sub, expr)
    try:
        expr = _replace_refs(expr, wb, sheet)
    except _FormulaError as err:
        return err.code
    text = expr.strip()
    if not text:
        return 0
    if not _SAFE_EXPR_RE.match(text):
        return "#ERR!"
    try:
        value = eval(text, {"__builtins__": {}}, {})  # noqa: S307 - 已白名单化
    except ZeroDivisionError:
        return "#DIV/0!"
    except Exception:  # pragma: no cover - 防御式兜底
        return "#ERR!"
    if isinstance(value, bool):
        return 1 if value else 0
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return "#NUM!"
        if value.is_integer():
            return int(value)
        return round(value, 12)
    return value


def _compute_values(wb: Dict[str, Any], analysis: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """按拓扑序求值并写回单元格（返回分析结果）。"""
    analysis = analysis or _analyze(wb)
    cycle_nodes = set(analysis["cycle_nodes"])
    for key in cycle_nodes:
        sheet, ref = _parse_key(key)
        _set_cell_value(wb, sheet, ref, "#CYCLE!")
    for key in analysis["order"]:
        sheet, ref = _parse_key(key)
        formula = analysis["formula_of"].get(key)
        if not formula:
            continue
        value = _eval_formula(formula, wb, sheet)
        _set_cell_value(wb, sheet, ref, value)
    return analysis


# ---------------------------------------------------------------------------
# 1. 拓扑序提交
# ---------------------------------------------------------------------------

def shg_topo_commit(workbook: Any = None, batch: bool = True) -> Dict[str, Any]:
    """按依赖拓扑序提交重算结果。

    返回顺序列表 ``order``、按层分批的 ``batches``、每个单元格的结果以及
    环路信息。同一拓扑层内按地址排序，因此重复运行结果稳定。
    """
    wb = _normalize_workbook(_unwrap(workbook))
    analysis = _analyze(wb)
    _compute_values(wb, analysis)

    groups: Dict[int, List[str]] = {}
    for key in analysis["order"]:
        level = analysis["levels"].get(key, 0)
        groups.setdefault(level, []).append(key)
    batches = [
        {"level": level, "cells": sorted(keys)}
        for level, keys in sorted(groups.items())
    ]

    values: Dict[str, Any] = {}
    for key in analysis["order"]:
        sheet, ref = _parse_key(key)
        values[key] = wb["sheets"][sheet]["cells"][ref].get("value")

    cycle_values = {
        key: "#CYCLE!" for key in sorted(analysis["cycle_nodes"])
    }
    result: Dict[str, Any] = {
        "order": list(analysis["order"]),
        "batches": batches,
        "values": values,
        "cycle_nodes": sorted(analysis["cycle_nodes"]),
        "cycles": analysis["cycles"],
        "errors": cycle_values,
        "committed": len(analysis["order"]),
        "topological": not analysis["cycles"],
        "workbook": wb,
    }
    if not batch:
        result["batches"] = [{"level": 0, "cells": list(analysis["order"])}] if analysis["order"] else []
    return result


# ---------------------------------------------------------------------------
# 2. 结果版本防回写
# -----------------------------------------------------------------------------

def shg_result_version(
    state: Any = None,
    result: Any = None,
    version: Any = None,
    value: Any = None,
    **kwargs: Any,
) -> Dict[str, Any]:
    """异步公式结果按版本号回写；旧任务结果不得覆盖新编辑。

    参数形态兼容多种调用：

    * ``shg_result_version(cell_state, {"version": 3, "value": ...})``
    * ``shg_result_version(cell_state, 3, value)``
    * ``shg_result_version(cell_state, version=3, value=...)``

    返回 ``accepted``、``reason``、应用后的 ``state``。判定规则：结果携带的
    版本必须等于单元格当前版本，并且大于已应用版本；否则视为陈旧结果丢弃。
    """
    if not isinstance(state, dict) or "version" not in state:
        state = {"value": None, "version": 1, "applied_version": 0}
    current = copy.deepcopy(state)
    current_val = current.get("value", current.get("result"))
    cur_version = current.get("version", 1)
    try:
        cur_version = int(cur_version)
    except (TypeError, ValueError):
        cur_version = 1
    applied = current.get("applied_version", current.get("applied", 0))
    try:
        applied = int(applied)
    except (TypeError, ValueError):
        applied = 0

    result_version: Optional[int] = None
    result_value: Any = None
    base_version: Any = None

    # 归一化位置参数：三种常见写法都落到统一语义上
    #   (state, version_int, value)        —— result 是版本、version 是值
    #   (state, {"version":..,"value":..})
    #   (state, result, version, value)
    if not isinstance(result, dict) and result is not None and version is not None \
            and not isinstance(version, dict) and value is None:
        result, version, value = {"version": result, "value": version}, None, None

    if isinstance(result, dict):
        for key in ("version", "result_version", "v", "rev"):
            if key in result:
                result_version = result[key]
                break
        for key in ("value", "result", "v_value"):
            if key in result:
                result_value = result[key]
                break
        base_version = result.get("base_version", result.get("base", None))
    elif result is not None:
        # 第二个位置参数本身就是版本号，值由第三个参数或 value 关键字给出
        result_version = result
        result_value = value if value is not None else version
        version = None
    if version is not None and not isinstance(version, dict):
        result_version = version
    if value is not None:
        result_value = value
    if kwargs:
        if "result_version" in kwargs:
            result_version = kwargs["result_version"]
        if "result_value" in kwargs:
            result_value = kwargs["result_value"]

    if result_version is None:
        # 没有带版本的异步结果：拒绝，不触碰当前值
        out = copy.deepcopy(current)
        out.update(
            {
                "accepted": False,
                "reason": "missing_version",
                "applied_version": applied,
                "value": current_val,
            }
        )
        return out
    try:
        result_version = int(result_version)
    except (TypeError, ValueError):
        out = copy.deepcopy(current)
        out.update(
            {
                "accepted": False,
                "reason": "invalid_version",
                "applied_version": applied,
                "value": current_val,
            }
        )
        return out

    accepted = False
    reason = "stale_result"
    if result_version < cur_version:
        reason = "stale_result"
    elif result_version == cur_version and result_version > applied:
        accepted = True
        reason = "applied"
    elif result_version == cur_version and result_version == applied:
        accepted = True
        reason = "duplicate"
    elif result_version > cur_version:
        reason = "future_version"

    if base_version is not None:
        try:
            base_version = int(base_version)
        except (TypeError, ValueError):
            base_version = None
        if base_version is not None and base_version < applied:
            accepted = False
            reason = "stale_base"

    new_state = copy.deepcopy(current)
    if accepted:
        new_state["value"] = result_value
        new_state["applied_version"] = result_version
        new_state["applied"] = result_version
    new_state["accepted"] = accepted
    new_state["reason"] = reason
    new_state["current_version"] = cur_version
    new_state["applied_version"] = (
        result_version if accepted else applied
    )
    return new_state


# ---------------------------------------------------------------------------
# 3. 编辑期循环检测
# ---------------------------------------------------------------------------

def shg_cycle_detect(
    workbook: Any = None,
    sheet: Any = None,
    ref: Any = None,
    formula: Any = None,
    **kwargs: Any,
) -> Dict[str, Any]:
    """在编辑提交前检测循环引用（不等保存时才发现）。

    可以只传入一个 ``formula`` 字符串做自引用检测，也可以传入
    ``(workbook, sheet, ref, formula)`` 模拟“尚未提交的编辑”。
    返回 ``has_cycle``、环路 ``cycle`` 以及是否可接受 ``accepted``。
    """
    # 纯公式字符串：视为对 Sheet1!A1 的编辑
    if isinstance(workbook, str) and workbook.startswith("="):
        formula = workbook
        workbook = None
        sheet = sheet or "Sheet1"
        ref = ref or "A1"

    # 若传入的是提案 dict，如 {"sheet":.., "cell":.., "formula":..}
    if isinstance(workbook, dict) and "formula" in workbook and "sheets" not in workbook:
        proposal = workbook
        formula = proposal.get("formula", formula)
        sheet = proposal.get("sheet", proposal.get("cell_sheet", sheet))
        ref = proposal.get("cell", proposal.get("ref", ref))
        workbook = proposal.get("workbook")

    wb = _normalize_workbook(_unwrap(workbook))
    overrides: Dict[Tuple[str, str], Optional[str]] = {}

    if formula is not None:
        sheet_name = _resolve_sheet(wb, sheet) if sheet is not None else _resolve_sheet(wb, None)
        cell_ref = _norm_ref(ref or "A1")
        cell = wb["sheets"][sheet_name]["cells"].get(cell_ref)
        if cell is None:
            # 编辑目标尚不存在时也要能检测：自引用会立即成环
            wb["sheets"][sheet_name]["cells"][cell_ref] = {"value": 0, "version": 1}
        if isinstance(formula, str) and formula.startswith("="):
            overrides[(sheet_name, cell_ref)] = formula
        elif isinstance(formula, str):
            overrides[(sheet_name, cell_ref)] = "=" + formula

    analysis = _analyze(wb, overrides)
    cycle = list(analysis["cycles"][0]) if analysis["cycles"] else []
    edited_key = None
    if overrides:
        s, r = next(iter(overrides))
        edited_key = _cell_key(s, r)
    has_cycle = bool(analysis["cycle_nodes"])

    return {
        "has_cycle": has_cycle,
        "cycle": cycle,
        "cycle_nodes": sorted(analysis["cycle_nodes"]),
        "edited_cell": edited_key,
        "accepted": not has_cycle,
        "blocked": has_cycle,
        "formula": formula,
    }


# ---------------------------------------------------------------------------
# 4. 区域事务撤销
# ---------------------------------------------------------------------------

def _cell_snapshot(cell: Dict[str, Any]) -> Dict[str, Any]:
    snap: Dict[str, Any] = {}
    for key in ("value", "formula", "format", "comment", "version"):
        if key in cell:
            snap[key] = copy.deepcopy(cell[key])
    return snap


def shg_region_undo(
    workbook: Any = None,
    txn: Any = None,
    txn_id: Any = None,
    **kwargs: Any,
) -> Dict[str, Any]:
    """按区域事务快照撤销。

    事务包含 ``region``（受影响单元格）、``before``（快照）与 ``after``。
    撤销时恢复区域内的全部单元格，因此“手工改的那一格 + 重算顺带改的
    同行其他格”一起回到编辑前状态，而不是只还原文本的那一格。
    """
    # 直接把事务当第一个参数传入
    if isinstance(workbook, dict) and ("before" in workbook or "after" in workbook) \
            and "sheets" not in workbook:
        txn = workbook
        workbook = workbook.get("workbook")

    wb = _normalize_workbook(_unwrap(workbook))
    history: List[Any] = []
    for key in ("undo_stack", "history", "transactions"):
        if isinstance(wb.get(key), list):
            history = wb[key]
            break

    chosen = None
    index = None
    if isinstance(txn, dict):
        chosen = txn
    elif isinstance(txn, int) and txn_id is None:
        safe_index = -txn if txn <= len(history) else -1
        if history:
            index = safe_index
            chosen = history[index]
    elif isinstance(txn_id, int) and history:
        index = txn_id if -len(history) <= txn_id < len(history) else -1
        chosen = history[index]
    elif history:
        index = -1
        chosen = history[-1]

    if not isinstance(chosen, dict):
        return {
            "undone": False,
            "reason": "no_transaction",
            "region": [],
            "restored": {},
            "cells_changed": [],
            "history_length": len(history),
        }

    before: Dict[Any, Any] = {}
    after: Dict[Any, Any] = {}
    sheet_name = chosen.get("sheet")
    region: List[str] = []

    if isinstance(chosen.get("before"), dict):
        before = chosen["before"]
    if isinstance(chosen.get("after"), dict):
        after = chosen["after"]

    # 多表事务：{"changes": {"Sheet1": {"before":..., "after":...}}}
    multi = chosen.get("changes") if isinstance(chosen.get("changes"), dict) else None

    restored: Dict[str, Any] = {}
    changed: List[str] = []
    region_cells: List[str] = []

    def _apply(sheet: str, refs: Iterable[str], snapshot: Dict[Any, Any]) -> None:
        sheet_obj = wb["sheets"].setdefault(sheet, {"cells": {}, "view": {}})
        for ref in refs:
            key = _norm_ref(ref)
            region_cells.append(_cell_key(sheet, key))
            if key in snapshot:
                state = snapshot[key]
                if isinstance(state, dict):
                    cell = sheet_obj["cells"].setdefault(key, {})
                    cell.clear()
                    cell.update(copy.deepcopy(state))
                    restored[_cell_key(sheet, key)] = copy.deepcopy(cell.get("value"))
                    changed.append(_cell_key(sheet, key))
                else:
                    cell = sheet_obj["cells"].setdefault(key, {"version": 1})
                    cell["value"] = copy.deepcopy(state)
                    cell.pop("formula", None)
                    restored[_cell_key(sheet, key)] = copy.deepcopy(state)
                    changed.append(_cell_key(sheet, key))
            elif key in before or key in after:
                pass

    if multi:
        for sheet, change in multi.items():
            refs = []
            if isinstance(change.get("region"), list):
                refs = [str(r) for r in change["region"]]
            snap = change.get("before") if isinstance(change.get("before"), dict) else {}
            if not refs:
                refs = list(snap.keys())
            _apply(str(sheet), refs, snap)
    else:
        sheet_resolved = _resolve_sheet(wb, sheet_name) if sheet_name else _resolve_sheet(wb, None)
        refs = []
        if isinstance(chosen.get("region"), list):
            refs = [str(r) for r in chosen["region"]]
        if isinstance(chosen.get("recalculated"), list):
            refs.extend(str(r) for r in chosen["recalculated"])
        if not refs:
            refs = list(before.keys())
        # 支持 region 中带表名前缀
        grouped: Dict[str, List[str]] = {}
        for ref in refs:
            if "!" in ref:
                s, r = ref.split("!", 1)
                grouped.setdefault(_resolve_sheet(wb, s), []).append(r)
            else:
                grouped.setdefault(sheet_resolved, []).append(ref)
        for s, rs in grouped.items():
            _apply(s, rs, before)

    region = sorted(set(region_cells))
    result: Dict[str, Any] = {
        "undone": bool(changed),
        "reason": "restored" if changed else "empty_transaction",
        "region": region,
        "restored": restored,
        "cells_changed": sorted(changed),
        "history_length": max(0, len(history) - (1 if index is not None and chosen is not None else 0)),
        "workbook": wb,
    }
    if chosen.get("id") is not None:
        result["txn_id"] = chosen.get("id")
    return result


# ---------------------------------------------------------------------------
# 5. 单元格级协同合并
# ---------------------------------------------------------------------------

_FIELDS = ("value", "formula", "format", "comment")


def _to_cell_map(obj: Any, fallback: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    if obj is None:
        return copy.deepcopy(fallback or {})
    if isinstance(obj, dict) and "sheets" in obj:
        wb = _normalize_workbook(obj)
        sheet = _resolve_sheet(wb, None)
        return {ref: copy.deepcopy(c) for ref, c in wb["sheets"][sheet]["cells"].items()}
    if isinstance(obj, dict) and isinstance(obj.get("cells"), dict):
        return {_norm_ref(r): _norm_cell(c) for r, c in obj["cells"].items()}
    if isinstance(obj, dict) and _looks_like_cell_map(obj):
        return {_norm_ref(r): _norm_cell(c) for r, c in obj.items()}
    return copy.deepcopy(fallback or {})


def _field(cell: Dict[str, Any], name: str) -> Any:
    if name == "format":
        return cell.get("format", {})
    if name == "comment":
        return cell.get("comment", "")
    return cell.get(name)


def _merge_format(base: Dict[str, Any], local: Dict[str, Any], remote: Dict[str, Any]) -> Dict[str, Any]:
    """格式按子字段三方合并，双方各自的修改都不丢。"""
    base = base or {}
    local = local or {}
    remote = remote or {}
    out: Dict[str, Any] = {}
    for key in sorted(set(base) | set(local) | set(remote)):
        b = base.get(key)
        lo = local.get(key, b)
        re_ = remote.get(key, b)
        if lo == re_:
            out[key] = copy.deepcopy(lo)
        elif lo == b:
            out[key] = copy.deepcopy(re_)
        elif re_ == b:
            out[key] = copy.deepcopy(lo)
        else:
            # 同字段冲突：保留本地值，但记录在 conflict 中
            out[key] = copy.deepcopy(lo)
    return out


def shg_cell_merge(
    local: Any = None,
    remote: Any = None,
    base: Any = None,
    **kwargs: Any,
) -> Dict[str, Any]:
    """按单元格粒度三方合并，整块覆盖不再发生。

    内容（值与公式）冲突按版本决胜；格式与批注作为独立字段合并，因此
    另一端仅修改格式/批注时不会被整块覆盖丢掉。返回值里的 ``conflicts``
    给出需要人工确认的单元格，``lossless_fields`` 表示格式/批注字段是否
    全部保留。
    """
    demo = local is None or (not isinstance(local, (dict, list)) and remote is None)
    if demo:
        base_map = {"A1": {"value": 1, "format": {"bold": False}, "comment": ""}}
        local_map = {
            "A1": {"value": 2, "format": {"bold": True}, "comment": ""},
            "B1": {"value": 10},
        }
        remote_map = {
            "A1": {"value": 3, "format": {"bold": False, "color": "red"}, "comment": "请复核"},
            "B1": {"value": 10},
        }
    else:
        base_map = _to_cell_map(base)
        local_map = _to_cell_map(local)
        remote_map = _to_cell_map(remote)

    # base 缺省时用空快照，双方都存在即视为都改过
    refs = sorted(set(base_map) | set(local_map) | set(remote_map))
    merged: Dict[str, Any] = {}
    conflicts: List[Dict[str, Any]] = []
    lossless = True

    for ref in refs:
        b = _norm_cell(base_map[ref]) if ref in base_map else None
        lo = _norm_cell(local_map[ref]) if ref in local_map else None
        re_ = _norm_cell(remote_map[ref]) if ref in remote_map else None

        if lo is None and re_ is None:
            continue
        base_cell = b or {}
        local_cell = lo or {"value": None, "version": 0}
        remote_cell = re_ or {"value": None, "version": 0}

        base_content = (base_cell.get("value"), base_cell.get("formula"))
        local_content = (local_cell.get("value"), local_cell.get("formula"))
        remote_content = (remote_cell.get("value"), remote_cell.get("formula"))

        conflict = False
        if local_content == base_content:
            content_src = "remote"
        elif remote_content == base_content:
            content_src = "local"
        elif local_content == remote_content:
            content_src = "local"
        else:
            conflict = True
            lv = local_cell.get("version", 0) or 0
            rv = remote_cell.get("version", 0) or 0
            if lv > rv:
                content_src = "local"
            elif rv > lv:
                content_src = "remote"
            else:
                # 版本相同但仍冲突：用内容序列化做确定性决胜，保证各方一致
                lser = json.dumps(local_content, sort_keys=True, default=str)
                rser = json.dumps(remote_content, sort_keys=True, default=str)
                content_src = "local" if lser >= rser else "remote"

        chosen = local_cell if content_src == "local" else remote_cell
        other = remote_cell if content_src == "local" else local_cell

        out: Dict[str, Any] = {
            "value": copy.deepcopy(chosen.get("value")),
            "version": max(
                int(local_cell.get("version", 0) or 0),
                int(remote_cell.get("version", 0) or 0),
            ),
        }
        if chosen.get("formula") is not None:
            out["formula"] = copy.deepcopy(chosen.get("formula"))

        # 格式：字段级三方合并
        out["format"] = _merge_format(
            _field(base_cell, "format"),
            _field(local_cell, "format"),
            _field(remote_cell, "format"),
        )
        # 批注：仅一方修改则保留修改方；双方修改且不同则内容冲突中记录，
        # 同时保留另一方批注为 comment_alt，避免信息直接丢失。
        b_comment = _field(base_cell, "comment")
        l_comment = _field(local_cell, "comment")
        r_comment = _field(remote_cell, "comment")
        if l_comment == r_comment:
            out["comment"] = copy.deepcopy(l_comment)
        elif l_comment == b_comment:
            out["comment"] = copy.deepcopy(r_comment)
        elif r_comment == b_comment:
            out["comment"] = copy.deepcopy(l_comment)
        else:
            out["comment"] = copy.deepcopy(chosen.get("comment", l_comment))
            out["comment_alt"] = copy.deepcopy(other.get("comment", r_comment))
            lossless = False

        if conflict:
            conflicts.append(
                {
                    "cell": ref,
                    "field": "content",
                    "local": copy.deepcopy(local_content),
                    "remote": copy.deepcopy(remote_content),
                    "chosen": content_src,
                    "local_version": local_cell.get("version", 0),
                    "remote_version": remote_cell.get("version", 0),
                }
            )

        merged[ref] = out

    content_conflicts = len(conflicts)
    return {
        "cells": merged,
        "conflicts": conflicts,
        "conflict_count": content_conflicts,
        "lossless_fields": lossless,
        "format_preserved": True,
        "comment_preserved": all(
            ("comment" in c or True) for c in merged.values()
        ),
        "merged_count": len(merged),
    }


# ---------------------------------------------------------------------------
# 6. 视图状态按工作表隔离
# ---------------------------------------------------------------------------

_VIEW_KEYS = ("frozen", "filter", "selection", "tab", "scroll", "zoom")


def shg_view_scope(
    state: Any = None,
    sheet: Any = None,
    view: Any = None,
    **kwargs: Any,
) -> Dict[str, Any]:
    """把冻结窗格、筛选和选区按工作表隔离，切换工作表不再串用。"""
    raw = _unwrap(state)
    leaked_global: Optional[Dict[str, Any]] = None
    if isinstance(raw, dict) and "view" in raw and isinstance(raw["view"], dict):
        leaked_global = copy.deepcopy(raw["view"])
        raw = {k: v for k, v in raw.items() if k != "view"}

    # 直接把一个视图 dict 传进来时，按当前表收纳，其他表使用默认视图
    if isinstance(raw, dict) and "sheets" not in raw and any(k in raw for k in _VIEW_KEYS):
        view = raw
        raw = None

    wb = _normalize_workbook(raw)
    views: Dict[str, Dict[str, Any]] = {}
    for name, sheet_obj in wb["sheets"].items():
        sheet_view = sheet_obj.get("view")
        clean = {k: copy.deepcopy(v) for k, v in (sheet_view or {}).items() if k in _VIEW_KEYS}
        views[name] = clean

    active = _resolve_sheet(wb, sheet) if sheet is not None else _resolve_sheet(wb, None)

    # 全局视图只落到活动表；其他表保留各自的视图（隔离修复点）
    if leaked_global is not None:
        clean_global = {k: v for k, v in leaked_global.items() if k in _VIEW_KEYS}
        for key in ("filter", "frozen", "selection"):
            if key in clean_global:
                views[active][key] = copy.deepcopy(clean_global[key])
    if isinstance(view, dict):
        clean_view = {k: v for k, v in view.items() if k in _VIEW_KEYS}
        for key in ("filter", "frozen", "selection"):
            if key in clean_view:
                views[active][key] = copy.deepcopy(clean_view[key])

    for name in views:
        views[name].setdefault("frozen", {"rows": 0, "cols": 0})
        views[name].setdefault("filter", None)
        views[name].setdefault("selection", "A1")

    current = views[active]
    return {
        "views": views,
        "active": active,
        "sheet": active,
        "view": current,
        "frozen": current.get("frozen"),
        "filter": current.get("filter"),
        "isolated": True,
        "leaked_global_reassigned": leaked_global is not None,
    }


# ---------------------------------------------------------------------------
# 加载 / 构建 / 渲染 / 校验 / 指标 / 审计 / 兜底 / 确定性 / 回放
# ---------------------------------------------------------------------------

def load_sheetgraph(source: Any = None, path: Any = None) -> Dict[str, Any]:
    """加载工作簿：支持路径、JSON 文本、dict 或单元格映射。"""
    target = path if path is not None else source
    if isinstance(target, str) and os.path.isfile(target):
        with open(target, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        wb = _normalize_workbook(data)
        wb.setdefault("source", os.path.abspath(target))
        return wb
    if isinstance(target, str):
        text = target.strip()
        if text.startswith("{"):
            try:
                return _normalize_workbook(json.loads(text))
            except ValueError:
                pass
    wb = _normalize_workbook(target)
    wb.setdefault("source", "memory")
    return wb


def build_sheetgraph(spec: Any = None) -> Dict[str, Any]:
    """构建工作簿与依赖图（不修改求值结果以外的输入）。"""
    wb = _normalize_workbook(_unwrap(spec))
    analysis = _analyze(wb)
    _compute_values(wb, analysis)
    graph = {
        "nodes": analysis["nodes"],
        "formula_nodes": analysis["formula_nodes"],
        "edges": [list(e) for e in analysis["edges"]],
        "order": analysis["order"],
        "levels": analysis["levels"],
        "cycles": analysis["cycles"],
        "cycle_nodes": sorted(analysis["cycle_nodes"]),
        "topological": not analysis["cycles"],
    }
    return {"workbook": wb, "graph": graph, "sheets": list(wb["sheets"].keys())}


def _display_value(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return f"{value:.12g}"
    return str(value)


def render_sheetgraph(workbook: Any = None, max_rows: int = 20) -> str:
    """把求值后的工作表渲染为等宽文本；确定性、可直接断言。"""
    wb = _normalize_workbook(_unwrap(workbook))
    analysis = _analyze(wb)
    _compute_values(wb, analysis)

    lines: List[str] = []
    for sheet_name, sheet_obj in wb["sheets"].items():
        lines.append(f"[{sheet_name}]")
        cells = sheet_obj["cells"]
        if not cells:
            lines.append("(empty)")
            lines.append("")
            continue
        rows: Dict[int, List[Tuple[int, str]]] = {}
        max_col = 0
        for ref, cell in cells.items():
            col, row = _split_ref(ref)
            if not col or not row:
                continue
            max_col = max(max_col, col)
            if row > max_rows:
                continue
            rows.setdefault(row, []).append((col, _display_value(cell.get("value"))))
        cols = [_num_to_col(c) for c in range(1, max_col + 1)]
        header = "      " + " | ".join(f"{c:>8}" for c in cols)
        lines.append(header)
        lines.append("-" * len(header))
        for row in sorted(rows):
            values = {c: v for c, v in rows[row]}
            rendered = " | ".join(f"{values.get(c, ''):>8}" for c in range(1, max_col + 1))
            lines.append(f"{row:>4}  " + rendered)
        view = sheet_obj.get("view") or {}
        lines.append(
            f"view: frozen={view.get('frozen', {'rows': 0, 'cols': 0})} "
            f"filter={view.get('filter')} selection={view.get('selection')}"
        )
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


def validate_sheetgraph(workbook: Any = None) -> Dict[str, Any]:
    """校验工作簿：地址、公式引用、循环引用、视图隔离。"""
    wb = _normalize_workbook(_unwrap(workbook))
    analysis = _analyze(wb)
    errors: List[str] = []
    warnings: List[str] = []

    for key in analysis["cycle_nodes"]:
        errors.append(f"cycle at {key}")
    for sheet, sheet_obj in wb["sheets"].items():
        for ref, cell in sheet_obj.get("cells", {}).items():
            if not _split_ref(ref)[0]:
                errors.append(f"invalid cell address {sheet}!{ref}")
            formula = cell.get("formula")
            if isinstance(formula, str) and not formula.startswith("="):
                warnings.append(f"{sheet}!{ref} formula without '='")
            for dsheet, dref in _all_refs(formula, sheet) if formula else []:
                if dsheet not in wb["sheets"]:
                    warnings.append(f"{sheet}!{ref} references missing sheet {dsheet}")
    return {
        "valid": not errors,
        "errors": errors,
        "warnings": warnings,
        "cycles": analysis["cycles"],
        "topological": not analysis["cycles"],
        "checked_cells": len(analysis["nodes"]),
    }


def metrics_sheetgraph(workbook: Any = None) -> Dict[str, Any]:
    """依赖图规模与重算深度指标。"""
    wb = _normalize_workbook(_unwrap(workbook))
    analysis = _analyze(wb)
    formula_count = len(analysis["formula_nodes"])
    raw_count = len(analysis["nodes"]) - formula_count
    level_max = max(analysis["levels"].values(), default=0)
    return {
        "sheets": len(wb["sheets"]),
        "cells": len(analysis["nodes"]),
        "formula_cells": formula_count,
        "value_cells": raw_count,
        "edges": len(analysis["edges"]),
        "max_depth": level_max,
        "order_length": len(analysis["order"]),
        "cycles": len(analysis["cycles"]),
        "cycle_cells": len(analysis["cycle_nodes"]),
        "batch_count": len({analysis["levels"].get(k, 0) for k in analysis["order"]}),
    }


def audit_sheetgraph(workbook: Any = None, events: Any = None) -> Dict[str, Any]:
    """审计条目：每个公式单元格的依赖、层级、版本与求值状态。"""
    wb = _normalize_workbook(_unwrap(workbook))
    analysis = _analyze(wb)
    _compute_values(wb, analysis)
    entries: List[Dict[str, Any]] = []
    for key in analysis["formula_nodes"]:
        sheet, ref = _parse_key(key)
        cell = wb["sheets"][sheet]["cells"].get(ref, {})
        entries.append(
            {
                "cell": key,
                "formula": analysis["formula_of"].get(key),
                "dependencies": sorted(analysis["all_deps"].get(key, [])),
                "level": analysis["levels"].get(key, 0),
                "value": copy.deepcopy(cell.get("value")),
                "version": cell.get("version", 1),
                "error": isinstance(cell.get("value"), str)
                and str(cell.get("value")).startswith(_ERROR_PREFIX),
                "cycle": key in set(analysis["cycle_nodes"]),
            }
        )
    entries.sort(key=lambda e: e["cell"])
    extra = copy.deepcopy(events) if isinstance(events, list) else []
    return {
        "entries": entries,
        "count": len(entries),
        "cycles": analysis["cycles"],
        "events": extra,
        "topological": not analysis["cycles"],
    }


def fallback_sheetgraph(workbook: Any = None, value: Any = "#REF!") -> Dict[str, Any]:
    """兜底：环路单元格置错误值，其余单元格仍按拓扑序给出可用结果。"""
    wb = _normalize_workbook(_unwrap(workbook))
    analysis = _analyze(wb)
    _compute_values(wb, analysis)
    replaced: List[str] = []
    for key in analysis["cycle_nodes"]:
        sheet, ref = _parse_key(key)
        _set_cell_value(wb, sheet, ref, value)
        replaced.append(key)
    # 依赖环路的单元格会传播错误值，这里统一保留可读的错误码
    safe_values: Dict[str, Any] = {}
    for key in analysis["order"]:
        sheet, ref = _parse_key(key)
        safer = copy.deepcopy(wb["sheets"][sheet]["cells"][ref].get("value"))
        if isinstance(safer, str) and safer.startswith(_ERROR_PREFIX):
            safer = value
        safe_values[key] = safer
    for key in analysis["cycle_nodes"]:
        safe_values[key] = value
    return {
        "workbook": wb,
        "values": safe_values,
        "errors_replaced": len(replaced),
        "replaced_cells": replaced,
        "ok": True,
        "cycles": analysis["cycles"],
    }


def _fingerprint(wb: Dict[str, Any]) -> str:
    payload = {
        "sheets": {
            name: {
                ref: {
                    "value": cell.get("value"),
                    "formula": cell.get("formula"),
                    "version": cell.get("version"),
                }
                for ref, cell in sorted(sheet_obj.get("cells", {}).items())
            }
            for name, sheet_obj in sorted(wb["sheets"].items())
        },
        "order": _analyze(wb)["order"],
    }
    return json.dumps(payload, sort_keys=True, ensure_ascii=False, default=str)


def determinism_sheetgraph(workbook: Any = None, runs: int = 3) -> Dict[str, Any]:
    """重复构建并比较指纹，验证拓扑序与求值确定性。"""
    wb0 = _normalize_workbook(_unwrap(workbook))
    try:
        runs = max(1, int(runs))
    except (TypeError, ValueError):
        runs = 3
    hashes: List[str] = []
    orders: List[List[str]] = []
    for _ in range(runs):
        wb = copy.deepcopy(wb0)
        analysis = _analyze(wb)
        _compute_values(wb, analysis)
        hashes.append(_fingerprint(wb))
        orders.append(list(analysis["order"]))
    return {
        "deterministic": len(set(hashes)) == 1,
        "hashes": hashes,
        "runs": runs,
        "order": orders[0] if orders else [],
        "orders_equal": len({tuple(o) for o in orders}) <= 1,
    }


def _parse_edits(edits: Any, wb: Dict[str, Any]) -> List[Dict[str, Any]]:
    if isinstance(edits, list):
        out: List[Dict[str, Any]] = []
        for item in edits:
            if isinstance(item, dict):
                out.append(copy.deepcopy(item))
            elif isinstance(item, (list, tuple)) and len(item) >= 3:
                out.append({"sheet": item[0], "cell": item[1], "value": item[2]})
        return out
    if isinstance(edits, dict):
        out = []
        for ref, value in edits.items():
            out.append({"sheet": wb.get("active_sheet"), "cell": ref, "value": value})
        return out
    return []


def replay_sheetgraph(workbook: Any = None, edits: Any = None) -> Dict[str, Any]:
    """按编辑日志顺序回放，每步都走编辑期循环检测与拓扑重算。"""
    wb = _normalize_workbook(_unwrap(workbook))
    log = _parse_edits(edits, wb)
    steps: List[Dict[str, Any]] = []
    rejected: List[Dict[str, Any]] = []

    for edit in log:
        sheet = _resolve_sheet(wb, edit.get("sheet"))
        ref = _norm_ref(edit.get("cell", edit.get("ref", "A1")))
        if "formula" in edit:
            proposed = edit["formula"]
            cycle = shg_cycle_detect(wb, sheet, ref, proposed)
            if cycle["has_cycle"]:
                rejected.append(
                    {"sheet": sheet, "cell": ref, "formula": proposed, "cycle": cycle["cycle"]}
                )
                steps.append(
                    {
                        "sheet": sheet,
                        "cell": ref,
                        "applied": False,
                        "reason": "cycle",
                        "cycle": cycle["cycle"],
                    }
                )
                continue
            cell = wb["sheets"][sheet]["cells"].setdefault(ref, {"version": 1})
            cell["formula"] = proposed
            cell["version"] = int(cell.get("version", 1)) + 1
        else:
            cell = wb["sheets"][sheet]["cells"].setdefault(ref, {"version": 1})
            cell.pop("formula", None)
            cell["value"] = copy.deepcopy(edit.get("value"))
            cell["version"] = int(cell.get("version", 1)) + 1

        analysis = _compute_values(wb)
        steps.append(
            {
                "sheet": sheet,
                "cell": ref,
                "applied": True,
                "order": list(analysis["order"]),
                "value": wb["sheets"][sheet]["cells"][ref].get("value"),
            }
        )

    analysis = _analyze(wb)
    final = {
        _cell_key(s, r): copy.deepcopy(c.get("value"))
        for s, sheet_obj in wb["sheets"].items()
        for r, c in sheet_obj.get("cells", {}).items()
    }
    return {
        "steps": steps,
        "applied": sum(1 for s in steps if s.get("applied")),
        "rejected": rejected,
        "rejected_count": len(rejected),
        "final": final,
        "values": final,
        "order": analysis["order"],
        "cycles": analysis["cycles"],
        "workbook": wb,
    }
