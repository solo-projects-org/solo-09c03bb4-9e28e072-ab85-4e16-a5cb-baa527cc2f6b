"""工作簿分析：依赖闭包、问题定位、受重量影响集合与重算求值。"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

import openpyxl

from . import formula as F

Key = Tuple[str, str]

# openpyxl 单元格 data_type 取值：
# n 数值 / f 公式 / s 文本 / b 布尔 / e 错误 / 空
TYPE_LABEL = {
    "n": "数值",
    "f": "公式",
    "s": "文本",
    "b": "布尔",
    "e": "错误值",
}


@dataclass
class Problem:
    kind: str  # unsupported | broken | circular | data
    location: str  # 工作表名!坐标
    message: str
    cycle: List[str] = field(default_factory=list)

    def to_dict(self) -> dict:
        return {"kind": self.kind, "location": self.location,
                "message": self.message, "cycle": self.cycle}


@dataclass
class CellInfo:
    key: Key
    data_type: str
    formula: Optional[str]
    value: Any  # 数值/文本（公式格为缓存值，可能为 None）
    ast: Any = None
    deps: List[Key] = field(default_factory=list)

    def to_dict(self) -> dict:
        return {
            "sheet": self.key[0],
            "coord": self.key[1],
            "data_type": self.data_type,
            "formula": self.formula,
            "value": self.value if _json_safe(self.value) else str(self.value),
            "deps": [f"{s}!{c}" for s, c in self.deps],
        }


def _json_safe(v: Any) -> bool:
    return isinstance(v, (int, float, str, bool)) or v is None


def loc(key: Key) -> str:
    return f"{key[0]}!{key[1]}"


@dataclass
class AnalysisResult:
    source_path: str
    sheet_names: List[str]
    summary_sheet: str
    weight_keys: List[Key]
    cells: Dict[Key, CellInfo]
    required: Set[Key]
    live: Set[Key]
    problems: List[Problem]
    order: List[Key]  # 拓扑求值顺序
    values: Dict[Key, Any]  # 源簿当前缓存/常量值
    affected: List[Key]  # 受重量影响的公式格（供页面展示）
    generation: int = 1  # 分析代次：每次重新分析 +1，旧页签据此失效

    def has_blocking(self) -> bool:
        return any(p.kind in ("unsupported", "broken", "circular", "data")
                   for p in self.problems)

    def to_dict(self) -> dict:
        return {
            "source_path": self.source_path,
            "sheet_names": self.sheet_names,
            "summary_sheet": self.summary_sheet,
            "weight_keys": [[s, c] for s, c in self.weight_keys],
            "cells": {loc(k): v.to_dict() for k, v in self.cells.items()},
            "required": sorted(loc(k) for k in self.required),
            "live": sorted(loc(k) for k in self.live),
            "problems": [p.to_dict() for p in self.problems],
            "order": [loc(k) for k in self.order],
            "values": {loc(k): v for k, v in self.values.items() if _json_safe(v)},
            "affected": [loc(k) for k in self.affected],
            "generation": self.generation,
        }

    @classmethod
    def from_dict(cls, d: dict) -> "AnalysisResult":
        def key(s: str) -> Key:
            sheet, coord = s.split("!", 1)
            return sheet, coord
        cells: Dict[Key, CellInfo] = {}
        for sk, cd in d["cells"].items():
            info = CellInfo(key=key(sk), data_type=cd["data_type"],
                            formula=cd["formula"], value=cd["value"],
                            deps=[key(x) for x in cd["deps"]])
            # 只重解析受限语法内的公式；不支持/断链公式的问题已在 problems 中
            if info.formula and info.formula != "__array__":
                try:
                    info.ast, _ = F.parse_formula(info.formula, info.key[0])
                except F.FormulaError:
                    info.ast = None
            cells[info.key] = info
        return cls(
            source_path=d["source_path"],
            sheet_names=d["sheet_names"],
            summary_sheet=d["summary_sheet"],
            weight_keys=[tuple(x) for x in d["weight_keys"]],
            cells=cells,
            required={key(x) for x in d["required"]},
            live={key(x) for x in d["live"]},
            problems=[Problem(**p) for p in d["problems"]],
            order=[key(x) for x in d["order"]],
            values={key(k): v for k, v in d["values"].items()},
            affected=[key(x) for x in d["affected"]],
            generation=int(d.get("generation", 1)),
        )


def _iter_cells(ws) -> Dict[str, CellInfo]:
    """读取单个工作表的非空格。"""
    out: Dict[str, CellInfo] = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            formula = None
            data_type = cell.data_type
            if data_type == "f":
                # openpyxl 对数组/共享公式返回 ArrayFormula 等对象
                raw = cell.value
                if isinstance(raw, str):
                    formula = raw
                else:
                    formula = getattr(raw, "text", None)
                    if formula is None:
                        data_type = "f"
                        out[cell.coordinate] = CellInfo(
                            key=(ws.title, cell.coordinate),
                            data_type="f", formula="__array__",
                            value=None)
                        continue
            out[cell.coordinate] = CellInfo(
                key=(ws.title, cell.coordinate),
                data_type=data_type, formula=formula, value=cell.value)
    return out


def analyze(source_path: str, summary_sheet: str,
            weight_keys: Sequence[Key], generation: int = 1) -> AnalysisResult:
    wb_f = openpyxl.load_workbook(source_path, data_only=False)
    wb_v = openpyxl.load_workbook(source_path, data_only=True)
    if summary_sheet not in wb_f.sheetnames:
        raise ValueError(f"工作簿中不存在汇总页 {summary_sheet!r}")
    sheet_set = set(wb_f.sheetnames)

    cells: Dict[Key, CellInfo] = {}
    for ws in wb_f.worksheets:
        for coord, info in _iter_cells(ws).items():
            cells[info.key] = info
    values: Dict[Key, Any] = {}
    for ws in wb_v.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None:
                    values[(ws.title, cell.coordinate)] = cell.value

    # 汇总页全部非空格都是“所需单元格”
    required: Set[Key] = {
        key for key in cells
        if key[0] == summary_sheet
    }

    problems: List[Problem] = []

    # 校验重量格
    norm_weights: List[Key] = []
    for key_ in weight_keys:
        if key_[0] not in sheet_set:
            problems.append(Problem("broken", loc(key_),
                                    f"重量格所在工作表 {key_[0]!r} 不存在"))
            continue
        info = cells.get(key_)
        if info is None:
            problems.append(Problem("data", loc(key_), "重量格为空，无法复称修改"))
            continue
        if info.data_type == "f":
            problems.append(Problem("unsupported", loc(key_),
                                    "重量格不能是公式格，只能是数值格"))
        elif info.data_type != "n":
            problems.append(Problem(
                "data", loc(key_),
                f"重量格必须是数值，当前为{TYPE_LABEL.get(info.data_type, info.data_type)}格"))
        else:
            norm_weights.append(key_)
            required.add(key_)

    # 解析所需集合中所有公式，做 DFS 闭包
    parsed: Set[Key] = set()

    def ensure_parsed(k: Key) -> Optional[CellInfo]:
        info = cells.get(k)
        if info is None:
            return None
        if info.ast is not None or info.formula is None or k in parsed:
            return info
        parsed.add(k)
        if info.formula == "__array__":
            problems.append(Problem("unsupported", loc(k),
                                    "数组/共享公式不受支持（仅允许 A1 单格引用、数值与四则运算）"))
            return info
        try:
            ast, refs = F.parse_formula(info.formula, info.key[0])
        except F.BrokenLink as exc:
            problems.append(Problem("broken", loc(k), str(exc)))
            return info
        except F.FormulaError as exc:
            problems.append(Problem("unsupported", loc(k), str(exc)))
            return info
        info.ast = ast
        for sheet, coord in refs:
            if sheet is None:  # 同页引用
                sheet = k[0]
            if sheet not in sheet_set:
                problems.append(Problem(
                    "broken", loc(k),
                    f"引用了不存在的工作表 {sheet!r}（{sheet}!{coord}）"))
                continue
            dep = (sheet, coord)
            info.deps.append(dep)
        return info

    color: Dict[Key, int] = {}  # 0=访问中 1=完成
    order: List[Key] = []
    cycle_seen: Set[frozenset] = set()

    def dfs(start: Key, stack: List[Key]) -> None:
        color[start] = 0
        stack.append(start)
        required.add(start)
        info = ensure_parsed(start)
        if info is not None and info.deps:
            for dep in info.deps:
                state = color.get(dep)
                if state == 0:
                    idx = stack.index(dep)
                    cyc_nodes = tuple(stack[idx:])
                    identity = frozenset(cyc_nodes)
                    if identity not in cycle_seen:
                        cycle_seen.add(identity)
                        problems.append(Problem(
                            "circular", loc(dep),
                            "存在循环引用，无法确定重算顺序",
                            cycle=[loc(x) for x in (*cyc_nodes, dep)]))
                    continue
                if state == 1:
                    continue
                dfs(dep, stack)
        color[start] = 1
        stack.pop()
        order.append(start)

    for seed in list(required):
        if color.get(seed) is None:
            dfs(seed, [])

    # 受重量影响集合：重量格反向可达的公式格
    reverse: Dict[Key, List[Key]] = {}
    for k in required:
        info = cells.get(k)
        if info and info.deps:
            for dep in info.deps:
                reverse.setdefault(dep, []).append(k)
    live: Set[Key] = set(norm_weights)
    stack = list(norm_weights)
    while stack:
        cur = stack.pop()
        for parent in reverse.get(cur, []):
            if parent not in live:
                live.add(parent)
                stack.append(parent)
    # 只有公式格需要保留公式，数据格只是取值
    live = {k for k in live if cells.get(k) and cells[k].data_type == "f"}
    live.update(norm_weights)

    # 求值（当前重量值），定位文本参与算术等数据问题
    data_problem_seen: Set[Key] = set()
    # 参与循环的格不求值（循环问题已单独报告，避免噪音）
    cyclic: Set[Key] = set()
    for p in problems:
        if p.kind == "circular":
            for sk in p.cycle:
                sheet, coord = sk.split("!", 1)
                cyclic.add((sheet, coord))

    def resolver(sheet: str, coord: str) -> float:
        k = (sheet, coord)
        info = cells.get(k)
        if info is None:
            return 0.0  # 空单元格按 0 参与运算，Excel 行为一致
        if info.data_type == "f":
            if k in eval_cache:
                return eval_cache[k]
            raise F.EvalError("依赖尚未求值")
        raw = values.get(k, info.value)
        if isinstance(raw, bool) or info.data_type == "b":
            raise F.EvalError("引用了布尔值，无法参与算术运算")
        if isinstance(raw, (int, float)):
            return float(raw)
        if raw is None:
            return 0.0
        raise F.EvalError(f"引用了文本值 {str(raw)[:30]!r}，无法参与算术运算")

    eval_cache: Dict[Key, float] = {}
    for k in order:
        info = cells.get(k)
        if info is None or info.data_type != "f" or info.ast is None:
            continue
        if k in cyclic:
            continue
        if any(dep in cyclic for dep in info.deps):
            continue  # 依赖循环链的格同样无法求值，不重复报数据问题
        try:
            eval_cache[k] = F.evaluate(info.ast, resolver)
        except F.EvalError as exc:
            if k not in data_problem_seen:
                data_problem_seen.add(k)
                problems.append(Problem("data", loc(k), f"无法计算：{exc}"))

    # openpyxl 写出的簿或未在 Excel 中保存过的簿没有公式缓存值，
    # 用引擎自身的求值结果补齐，供导出时“折数值”使用。
    for k, val in eval_cache.items():
        if values.get(k) is None:
            values[k] = val

    problems.sort(key=lambda p: (p.kind, p.location))

    affected = [k for k in order if k in live and cells.get(k)
                and cells[k].data_type == "f"]

    return AnalysisResult(
        source_path=source_path,
        sheet_names=wb_f.sheetnames,
        summary_sheet=summary_sheet,
        weight_keys=norm_weights,
        cells=cells,
        required=required,
        live=live,
        problems=problems,
        order=order,
        values=values,
        affected=affected,
        generation=generation,
    )


def _constant_resolver(result: AnalysisResult, weights: Dict[Key, float],
                       cache: Dict[Key, float]):
    """构造解析器：重量格取新值，常量格取分析值，公式格取当前缓存。"""

    def resolver(sheet: str, coord: str) -> float:
        k = (sheet, coord)
        if k in weights:
            return float(weights[k])
        info = result.cells.get(k)
        if info is None:
            return 0.0
        if info.data_type == "f":
            if k in cache:
                return cache[k]
            if k in result.values and isinstance(result.values[k], (int, float)):
                return float(result.values[k])
            raise F.EvalError(f"{loc(k)} 缺少缓存值，无法重算")
        raw = weights.get(k, result.values.get(k, info.value))
        if isinstance(raw, bool) or info.data_type == "b":
            raise F.EvalError("引用了布尔值")
        if isinstance(raw, (int, float)):
            return float(raw)
        if raw is None:
            return 0.0
        raise F.EvalError(f"引用了文本值 {str(raw)[:30]!r}")

    return resolver


def recalc(result: AnalysisResult, new_weights: Dict[Key, float]) -> Dict[Key, float]:
    """给定新重量值，按拓扑顺序全量重算公式，返回全部 live 公式格的新值。

    每次调用都重新求值每个公式格（完整重算，作为增量试算的对照基准）。
    """
    cache: Dict[Key, float] = {}
    resolver = _constant_resolver(result, new_weights, cache)
    out: Dict[Key, float] = {}
    for k in result.order:
        info = result.cells.get(k)
        if info is None or info.data_type != "f" or info.ast is None:
            continue
        try:
            val = F.evaluate(info.ast, resolver)
        except F.EvalError as exc:
            raise F.EvalError(f"{loc(k)} 重算失败：{exc}") from exc
        cache[k] = val
        if k in result.live:
            out[k] = val
    return out


# ---- 连续试算：增量求值引擎 ----------------------------------------------


class RecalcEvalError(F.EvalError):
    """试算求值失败，携带出错格位置（工作表!坐标）。"""

    def __init__(self, location: str, message: str):
        super().__init__(f"{location} 重算失败：{message}")
        self.location = location


@dataclass
class RecalcState:
    """单个页签连续试算的会话状态。

    - weights：上次成功试算使用的整组重量；
    - values：上次成功试算后全部公式格的取值（live 与非 live 都保留，
      因为 live 公式可能依赖非 live 公式）；
    - generation：创建状态时任务的分析代次，任务重新分析后旧状态失效。
    """

    weights: Dict[Key, float]
    values: Dict[Key, float]
    generation: int = 0

    def snapshot(self) -> "RecalcState":
        return RecalcState(dict(self.weights), dict(self.values), self.generation)


def _formula_cells(result: AnalysisResult) -> List[Key]:
    """拓扑顺序中可求值的全部公式格（复用分析期已解析的 AST，不再解析）。"""
    return [k for k in result.order
            if result.cells.get(k) is not None
            and result.cells[k].data_type == "f"
            and result.cells[k].ast is not None]


def _state_resolver(result: AnalysisResult, weights: Dict[Key, float],
                    values: Dict[Key, float]):
    """基于某一成功状态取值的解析器：重量取新值，公式取状态值，常量取分析值。"""

    def resolver(sheet: str, coord: str) -> float:
        k = (sheet, coord)
        if k in weights:
            return float(weights[k])
        info = result.cells.get(k)
        if info is None:
            return 0.0
        if info.data_type == "f":
            if k in values:
                return float(values[k])
            if k in result.values and isinstance(result.values[k], (int, float)):
                return float(result.values[k])
            raise F.EvalError(f"{loc(k)} 缺少缓存值，无法重算")
        raw = weights.get(k, result.values.get(k, info.value))
        if isinstance(raw, bool) or info.data_type == "b":
            raise F.EvalError("引用了布尔值")
        if isinstance(raw, (int, float)):
            return float(raw)
        if raw is None:
            return 0.0
        raise F.EvalError(f"引用了文本值 {str(raw)[:30]!r}")

    return resolver


def initial_state(result: AnalysisResult, generation: int) -> RecalcState:
    """页签首次试算前的初始状态：重量取源簿值，公式格全量求值一次。"""
    weights: Dict[Key, float] = {}
    for k in result.weight_keys:
        raw = result.values.get(k)
        weights[k] = float(raw) if isinstance(raw, (int, float)) else 0.0
    values: Dict[Key, float] = {}
    resolver = _state_resolver(result, weights, values)
    for k in _formula_cells(result):
        info = result.cells[k]
        try:
            values[k] = F.evaluate(info.ast, resolver)
        except F.EvalError as exc:
            raise RecalcEvalError(loc(k), str(exc)) from exc
    return RecalcState(weights=weights, values=values, generation=generation)


def _lookup_value(result: AnalysisResult, weights: Dict[Key, float],
                  values: Dict[Key, float], k: Key) -> float:
    """取某格在给定重量/公式值状态下的数值（文本/布尔由求值期另行报错）。"""
    if k in weights:
        return float(weights[k])
    info = result.cells.get(k)
    if info is not None and info.data_type == "f":
        return float(values[k])
    raw = weights.get(k, result.values.get(k, info.value if info else None))
    if isinstance(raw, bool):
        raise F.EvalError("引用了布尔值")
    if isinstance(raw, (int, float)):
        return float(raw)
    if raw is None:
        return 0.0
    raise F.EvalError(f"引用了文本值 {str(raw)[:30]!r}")


def trial_recalc(
    result: AnalysisResult,
    state: RecalcState,
    new_weights: Dict[Key, float],
) -> Tuple[RecalcState, List[Key], Dict[Key, float]]:
    """一轮连续试算：只重算“直接引用值发生变化”可达的公式格。

    每个公式格在本轮至多求值一次；求值在临时副本上进行，任一格失败则
    原状态（上次成功结果）原样保留，异常携带出错格位置。

    返回 (新状态, 本轮实际求值的公式格（按拓扑序）, 仅含变化格的 live 差值)。
    """
    if state.generation != result.generation:
        raise ValueError("任务已重新分析，旧试算状态失效")

    formula_set = set(_formula_cells(result))
    # 反向依赖：dep -> 引用它的公式格（dep 可以是重量格、常量格或其他公式格）
    reverse: Dict[Key, List[Key]] = {}
    for k in formula_set:
        for dep in result.cells[k].deps:
            reverse.setdefault(dep, []).append(k)

    # 种子：重量相对上次成功值发生变化的重量格
    changed_weights: Set[Key] = {
        k for k in result.weight_keys
        if float(new_weights.get(k, state.weights.get(k, 0.0)))
        != float(state.weights.get(k, 0.0))}

    # 结构上可能受影响的公式格（沿反向依赖闭包），后续还需按“直接引用值是否
    # 真的变化”再筛一遍，避免值未变的格被无谓重算与级联。
    candidates: Set[Key] = set()
    stack = list(changed_weights)
    while stack:
        cur = stack.pop()
        for parent in reverse.get(cur, []):
            if parent not in candidates:
                candidates.add(parent)
                stack.append(parent)

    # 在副本上求值，失败不污染上次成功状态
    next_weights = dict(state.weights)
    next_weights.update({k: float(v) for k, v in new_weights.items()})
    next_values = dict(state.values)
    resolver = _state_resolver(result, next_weights, next_values)
    eval_order: List[Key] = []

    # 拓扑序保证依赖先于自身；每个公式格本轮至多求值一次
    for k in result.order:
        if k not in candidates:
            continue
        info = result.cells[k]
        # 只有“直接引用的值”相对上次成功状态发生变化才真正重算
        if all(_lookup_value(result, next_weights, next_values, dep)
               == _lookup_value(result, state.weights, state.values, dep)
               for dep in info.deps):
            continue
        try:
            next_values[k] = F.evaluate(info.ast, resolver)
        except F.EvalError as exc:
            raise RecalcEvalError(loc(k), str(exc)) from exc
        eval_order.append(k)

    new_state = RecalcState(weights=next_weights, values=next_values,
                            generation=state.generation)
    # 只回传取值真正变化的 live 公式格
    delta: Dict[Key, float] = {}
    for k in result.affected:
        new_val = new_state.values.get(k)
        old_val = state.values.get(k)
        if new_val != old_val:
            delta[k] = new_val
    return new_state, eval_order, delta
