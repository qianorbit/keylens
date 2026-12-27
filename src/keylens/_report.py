# -*- coding: utf-8 -*-
"""KeyLens 报告层：审计入口、报告类与展示/导出逻辑。

职责：
1. 校验 audit() 入参：key 为非空标头字符串、max_examples 为非负整数；
2. 调用 _reader.read_inputs 读取单元格、_compare.compare 计算配对与分组统计；
3. 组装 issues：确定错配（FALSE_MATCH / MISSED_MATCH）优先，其后是风险提示；
   风险按类别以 max_examples 限量示例，risk_counts 累计总数，不受限量影响；
4. 向 summary 追加 risk_counts 与 errors；提供 .show() / .to_dict() / .to_json()。

显示值只作展示（整数显示按 width 补零）；错漏判定全部来自 _compare.compare，
本模块不重新计算 matches / false_matches / missed_matches。
"""

from __future__ import annotations

import json
import re

from ._compare import compare
from ._reader import read_inputs

__all__ = ["AuditReport", "audit"]

CONFIRMED_CODES = ("FALSE_MATCH", "MISSED_MATCH")
CELL_RISK_CODES = (
    "PRECISION_RISK",
    "DATE_RISK",
    "FORMULA",
    "EXCEL_ERROR",
    "UNSUPPORTED_FORMAT",
    "MERGED_CELL",
)

_RISK_TEXT = {
    "PRECISION_RISK": "数值位数较多，Excel/pandas 导入时可能丢失精度",
    "DATE_RISK": "日期键：不同日期格式可能被当作不同键",
    "FORMULA": "键为公式结果，导入时可能取到公式而非计算值",
    "EXCEL_ERROR": "键为 Excel 错误值（如 #DIV/0!）",
    "UNSUPPORTED_FORMAT": "单元格格式不受支持，读取结果可能失真",
    "MERGED_CELL": "键位于合并单元格，仅左上角单元格有值",
    "LEADING_ZERO": "导入值与显示编号不一致，去掉前导零后等值",
    "NULL_MATCH": "pandas 空值相互匹配，空键并非有效键",
    "DUPLICATE_KEY": "键在单侧或两侧重复出现",
    "JOIN_EXPANSION": "键重复出现，合并时产生多对多膨胀",
}

_CODE_LABEL = {
    "FALSE_MATCH": "错配",
    "MISSED_MATCH": "漏配",
    "PRECISION_RISK": "精度风险",
    "DATE_RISK": "日期风险",
    "FORMULA": "公式键",
    "EXCEL_ERROR": "错误值",
    "UNSUPPORTED_FORMAT": "格式不支持",
    "MERGED_CELL": "合并单元格",
    "LEADING_ZERO": "前导零",
    "NULL_MATCH": "空键匹配",
    "DUPLICATE_KEY": "重复键",
    "JOIN_EXPANSION": "合并膨胀",
}


def _check_key(key):
    """校验单列或有序复合键；返回规范化 tuple（字符串保持原值）。"""
    if isinstance(key, str):
        if not key.strip():
            raise ValueError("key 必须是非空标头字符串")
        return key
    if isinstance(key, (tuple, list)) and key and all(
            isinstance(item, str) and item.strip() for item in key):
        if len(set(key)) != len(key):
            raise ValueError("key columns must be unique")
        return tuple(key)
    raise ValueError("key must be a non-empty string or ordered tuple/list of strings")


def _check_max_examples(max_examples):
    """max_examples 必须是非负整数（0 表示不列示例）。"""
    if isinstance(max_examples, bool) or not isinstance(max_examples, int) or max_examples < 0:
        raise ValueError("max_examples 必须是非负整数")
    return max_examples


def _display_of(cell):
    """展示值（仅作展示）：数字按 width 补零，文本原样，blank/unknown 为 None。"""
    kind = cell["kind"]
    if kind == "number":
        digits = cell["digits"]
        if not digits:
            return None
        width = cell["width"]
        if width > 0 and re.fullmatch(r"-?\d+", digits) and len(digits) < width:
            return digits.zfill(width)
        return digits
    if kind == "text":
        return cell["value"]
    return None


def _side(cell):
    """单侧展示信息。"""
    return {
        "file": cell["file"],
        "sheet": cell["sheet"],
        "coordinate": cell["coordinate"],
        "value": cell["value"],
        "data_type": cell["data_type"],
        "number_format": cell["number_format"],
        "imported": cell["imported"],
        "display": _display_of(cell),
        "components": list(cell.get("components", ())),
    }


def _strip_zeros(text):
    stripped = text.strip()
    if re.fullmatch(r"-?\d+", stripped):
        return stripped.lstrip("0") or "0"
    return stripped


def _leading_zero_modes(cell):
    """真正受前导零丢失影响的模式：仅针对真正开头有 0 的全数字显示编号，排除空白差异。"""
    display = _display_of(cell)
    if display is None or not re.fullmatch(r"0\d+", display):
        return []
    affected = []
    for mode, read in cell["imported"].items():
        if read is None:
            continue
        if isinstance(read, float) and read.is_integer():
            text = str(int(read))  # 整值 float（如 pd 缺失值导入的 123.0）先规范成 123，仅用于提示
        else:
            text = str(read)
        if text.strip() == display.strip():
            continue
        if _strip_zeros(text.strip()) == _strip_zeros(display):
            affected.append(mode)
    return affected


def _match_reason(code, left_cell, right_cell):
    """确定错配的实际原因（仅描述，不重算对错）。"""
    if (
        left_cell["kind"] == "blank"
        or right_cell["kind"] == "blank"
        or (
            all(v is None for v in left_cell["imported"].values())
            and all(v is None for v in right_cell["imported"].values())
        )
    ):
        return "pandas 空值相互匹配，空键并非有效键"
    left_display = _display_of(left_cell)
    right_display = _display_of(right_cell)
    if code == "FALSE_MATCH":
        if (
            left_display is not None
            and right_display is not None
            and left_display != right_display
        ):
            if left_cell["width"] > 0 or right_cell["width"] > 0:
                return "Excel 补零格式未随数值导入，显示不同的编号被合并"
            return "推断为相同值，但导入后的键不同"
        return "错配：左右键值不一致"
    if code == "MISSED_MATCH":
        return "按显示编号应匹配，但导入后的键不同"
    return ""


def _save_risk(issues, risk_counts, risk_saved, max_examples, code, modes, left, right, reason):
    """先累加 risk_counts，该类别未达上限才创建并保存示例，控制内存。"""
    risk_counts[code] = risk_counts.get(code, 0) + 1
    if risk_saved.get(code, 0) < max_examples:
        risk_saved[code] = risk_saved.get(code, 0) + 1
        issues.append({
            "code": code,
            "modes": modes,
            "left": _side(left) if left is not None else None,
            "right": _side(right) if right is not None else None,
            "reason": reason,
        })


class AuditReport:
    """一次审计的结果。

    属性：
      summary：dict，含 left_rows / right_rows / expected_pairs / false_matches /
        missed_matches / excluded_rows / modes，另加 risk_counts 与 errors；
      issues：list[dict]，确定异常 code 为 FALSE_MATCH / MISSED_MATCH，
        每条含 code、modes、left、right、reason；风险提示为对应风险 code。
    """

    def __init__(self, summary, issues):
        self._summary = summary
        self._issues = issues

    @property
    def summary(self):
        return self._summary

    @property
    def issues(self):
        return self._issues

    def to_dict(self):
        """返回 {summary, issues}。"""
        return {"summary": self._summary, "issues": self._issues}

    def to_json(self):
        """返回合法中文 JSON 字符串（ensure_ascii=False，不允许 NaN）。"""
        return json.dumps(self.to_dict(), ensure_ascii=False, allow_nan=False, default=str)

    def show(self):
        """向 stdout 打印可读的中文报告，并返回同样的文本。"""
        summary = self._summary
        confirmed = [item for item in self._issues if item["code"] in CONFIRMED_CODES]
        risks = [item for item in self._issues if item["code"] not in CONFIRMED_CODES]
        n_false = summary.get("false_matches")
        n_missed = summary.get("missed_matches")
        lines = ["KeyLens 审计结果", "=" * 40]
        if n_false is None or n_missed is None:
            lines.append("匹配异常：无法判定（比较模式不可用）")
        else:
            lines.append(f"发现 {n_false + n_missed} 个匹配异常（错配 {n_false}，漏配 {n_missed}）")
        lines.append(
            f"左表 {summary.get('left_rows')} 行，右表 {summary.get('right_rows')} 行，"
            f"预期配对 {summary.get('expected_pairs')} 对，排除 {summary.get('excluded_rows')} 行"
        )
        risk_counts = summary.get("risk_counts") or {}
        if risk_counts:
            counts_text = "、".join(
                f"{_CODE_LABEL.get(code, code)}×{count}" for code, count in risk_counts.items()
            )
            lines.append(f"风险计数：{counts_text}")
        else:
            lines.append("风险计数：无")
        errors = summary.get("errors") or {}
        if errors:
            lines.append(f"注意：{len(errors)} 个比较模式不可用，以下统计可能不完整")
        if (summary.get("excluded_rows") or 0) > 0:
            lines.append(f"注意：有 {summary['excluded_rows']} 行被排除，未纳入确定错漏判定")
        modes = summary.get("modes") or {}
        if not modes:
            lines.append("注意：没有可用的比较模式，未进行配对比较")
        if confirmed:
            lines.append("")
            lines.append(f"── 匹配异常（{len(confirmed)} 条示例）──")
            for number, issue in enumerate(confirmed, 1):
                label = _CODE_LABEL.get(issue["code"], issue["code"])
                mode_text = "、".join(issue["modes"]) or "无"
                lines.append(f"{number}. [{label}] {issue['code']} ｜ 模式: {mode_text}")
                for prefix, side in (("左", issue["left"]), ("右", issue["right"])):
                    lines.append(
                        f"   {prefix}: {side['file']}/{side['sheet']}/{side['coordinate']}  "
                        f"值={side['value']!r}  格式={side['number_format']}  显示={side['display']!r}"
                    )
                lines.append(f"   原因: {issue['reason']}")
        if risks:
            lines.append("")
            lines.append(f"── 风险提示（{len(risks)} 条示例，不计入匹配异常）──")
            for number, issue in enumerate(risks, 1):
                label = _CODE_LABEL.get(issue["code"], issue["code"])
                mode_text = "、".join(issue["modes"]) or "无"
                lines.append(f"{number}. [{label}] {issue['code']} ｜ 模式: {mode_text}")
                for prefix, side in (("左", issue["left"]), ("右", issue["right"])):
                    if side is not None:
                        lines.append(
                            f"   {prefix}: {side['file']}/{side['sheet']}/{side['coordinate']}  "
                            f"值={side['value']!r}  显示={side['display']!r}"
                        )
                lines.append(f"   原因: {issue['reason']}")
        if modes:
            lines.append("")
            lines.append("── 模式统计 ──")
            for name, mode_summary in modes.items():
                lines.append(
                    f"  {name}: 匹配 {mode_summary['matches']}，错配 {mode_summary['false_matches']}，"
                    f"漏配 {mode_summary['missed_matches']}，空键 {mode_summary['null_matches']}，"
                    f"多余 {mode_summary['extra_rows']}，左重复 {mode_summary['duplicate_left']}，"
                    f"右重复 {mode_summary['duplicate_right']}"
                )
        if errors:
            lines.append("")
            lines.append("── 模式错误 ──")
            for name, message in errors.items():
                lines.append(f"  {name}: {message}")
        text = "\n".join(lines)
        print(text)
        return text


def audit(left, right, *, key, left_sheet=0, right_sheet=0, max_examples=20):
    """审计两个 Excel 工作簿的键列一致性，返回 AuditReport。

    参数：
      left, right：工作簿路径（str 或 Path）；
      key：键列标头名（非空字符串）；
      left_sheet, right_sheet：工作表索引（int）或名称（str）；
      max_examples：每类示例上限（非负整数；0 表示不列示例）。

    异常：
      ValueError：入参非法或工作簿无法读取；
      FileNotFoundError：工作簿文件不存在。
    """
    _check_key(key)
    _check_max_examples(max_examples)
    inputs = read_inputs(left, right, key, left_sheet, right_sheet)
    return _audit_from_inputs(inputs, max_examples)


def _audit_from_inputs(inputs, max_examples):
    """Build precisely the same report from an already-read input pair."""
    cells, nleft, modes, errors = inputs
    summary, pairs, profiles = compare(cells, nleft, modes, max_examples)

    mode_names = list(summary["modes"])

    issues = []
    risk_counts = {}
    risk_saved = {}

    # 1) 确定错配：来自 compare 的 pairs（已按类别去重并限量）
    for code, left_index, right_index, pair_modes in pairs:
        left_cell = cells[left_index]
        right_cell = cells[right_index]
        issues.append({
            "code": code,
            "modes": list(pair_modes),
            "left": _side(left_cell),
            "right": _side(right_cell),
            "reason": _match_reason(code, left_cell, right_cell),
        })

    # 2) 来源风险与前导零风险（单元格级，不影响匹配总数）
    for index, cell in enumerate(cells):
        left_cell = cell if index < nleft else None
        right_cell = cell if index >= nleft else None
        risk = cell["risk"]
        if risk in CELL_RISK_CODES:
            _save_risk(
                issues, risk_counts, risk_saved, max_examples,
                risk, mode_names, left_cell, right_cell, _RISK_TEXT[risk],
            )
        affected = _leading_zero_modes(cell)
        if affected:
            _save_risk(
                issues, risk_counts, risk_saved, max_examples,
                "LEADING_ZERO", affected, left_cell, right_cell, _RISK_TEXT["LEADING_ZERO"],
            )

    # 3) 重复键与合并膨胀：按 profiles 的每键频次判断
    for profile_name, (ids, counts) in profiles.items():
        first_left, first_right = {}, {}
        for index, group_id in enumerate(ids):
            if index < nleft:
                first_left.setdefault(group_id, index)
            else:
                first_right.setdefault(group_id, index)
        seen = set()
        for group_id in list(first_left) + list(first_right):
            if group_id in seen:
                continue
            seen.add(group_id)
            freq_row = first_left.get(group_id, first_right.get(group_id))
            left_freq, right_freq = counts[freq_row]
            if left_freq > 1 or right_freq > 1:
                left_side = cells[first_left[group_id]] if group_id in first_left else None
                right_side = cells[first_right[group_id]] if group_id in first_right else None
                _save_risk(
                    issues, risk_counts, risk_saved, max_examples,
                    "DUPLICATE_KEY", [profile_name], left_side, right_side,
                    f"该键左侧重复 {left_freq} 次、右侧重复 {right_freq} 次",
                )
                if left_freq > 0 and right_freq > 1:
                    _save_risk(
                        issues, risk_counts, risk_saved, max_examples,
                        "JOIN_EXPANSION", [profile_name], left_side, right_side,
                        f"左表出现 {left_freq} 次、右表出现 {right_freq} 次，左表视角多出 {left_freq * (right_freq - 1)} 行",
                    )

    # One representative matching null-containing key per import mode. Composite
    # groups retain their other components: (null, A) cannot match (null, B).
    for mode_name, group_ids in modes.items():
        if not summary["modes"][mode_name]["null_matches"]:
            continue
        left_nulls = {}
        for i, gid in enumerate(group_ids):
            if gid != 0 and mode_name not in cells[i].get("_null_modes", ()):
                continue
            if i < nleft:
                left_nulls.setdefault(gid, i)
            elif gid in left_nulls:
                _save_risk(
                    issues, risk_counts, risk_saved, max_examples, "NULL_MATCH",
                    [mode_name], cells[left_nulls[gid]], cells[i],
                    _RISK_TEXT["NULL_MATCH"],
                )
                break

    summary["risk_counts"] = risk_counts
    summary["errors"] = errors
    return AuditReport(summary, issues)
