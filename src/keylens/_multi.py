# -*- coding: utf-8 -*-
"""keylens._multi — 多表比较工作流：基准对比与全表两两对比。

在旧 keylens.audit（单表对审计）之上提供两种多表工作流，每次调用只准备一次相同来源：

* audit_baseline(tables, *, reference, key, max_examples=20)：
  对每个非基准表按输入顺序与基准表比较，使用单表对审计的结果计算；左标签=基准，
  右标签=候选；
* audit_all_pairs(tables, *, key, max_examples=20)：
  按映射顺序取所有 i<j 的唯一无序对，左=较早表、右=较晚表，各对独立计算结果。

两者都返回 MultiTableReport，聚合每个 TableComparison（单表对
AuditReport 的包装）：.summary / .issues / .relations / .workflow /
.reference / .status，以及 .show() / .to_dict() / .to_json()。

单关系状态：false+missed>0 → fail；否则 errors 非空或 excluded_rows>0
或 risk_counts 非空 → review；否则 pass。总状态取最严重（fail>review>pass）。
false_matches / missed_matches 在旧 AuditReport 中可能为 None（模式全不
可用），聚合时安全当 0，但关系状态仍按 errors 判定。
"""
from __future__ import annotations

import json
import os
from dataclasses import dataclass

from ._report import AuditReport, _CODE_LABEL, _audit_from_inputs, _check_key, _check_max_examples
from ._reader import prepare_input, read_prepared
from ._tables import Table, normalize_tables

__all__ = ["TableComparison", "MultiTableReport", "audit_baseline", "audit_all_pairs"]

_WORKFLOW_TEXT = {
    "baseline": "基准对比：每个候选表与基准表逐一比较",
    "all_pairs": "全表两两对比：按输入顺序取所有 i<j 表对",
}

_STATUS_TEXT = {"pass": "通过", "review": "需复核", "fail": "不通过"}
_STATUS_ORDER = {"pass": 0, "review": 1, "fail": 2}


def _num(value):
    """None 安全数值聚合：模式全不可用时 false/missed 为 None，按 0 计。"""
    return 0 if value is None else value


def _relation_status(summary):
    """单关系状态：false+missed>0 → fail；否则 errors/排除行/风险 → review；否则 pass。"""
    if _num(summary.get("false_matches")) + _num(summary.get("missed_matches")) > 0:
        return "fail"
    if summary.get("errors") or _num(summary.get("excluded_rows")) > 0 or summary.get("risk_counts"):
        return "review"
    return "pass"


def _risk_text(risk_counts):
    """风险计数的中文展示文本；无风险时为 无。"""
    if not risk_counts:
        return "无"
    return "、".join(
        "%s×%d" % (_CODE_LABEL.get(code, code), count)
        for code, count in risk_counts.items())


@dataclass(frozen=True)
class TableComparison:
    """一次单表对比较结果：左/右标签 + 旧 audit 的 AuditReport。"""

    left: str
    right: str
    report: AuditReport

    @property
    def summary(self):
        return self.report.summary

    @property
    def issues(self):
        return self.report.issues

    def to_dict(self):
        """返回 {left, right, summary, issues}。"""
        return {
            "left": self.left,
            "right": self.right,
            "summary": self.report.summary,
            "issues": self.report.issues,
        }


class MultiTableReport:
    """多表比较的聚合结果（由 audit_baseline / audit_all_pairs 产生）。

    属性：
      workflow："baseline" 或 "all_pairs"；
      reference：基准表标签（all_pairs 为 None）；
      status：所有关系中最严重的状态（fail>review>pass）；
      summary：聚合 dict，字段 workflow / status / reference / table_count /
        comparison_count / tables / false_matches / missed_matches /
        risk_counts / errors / relations；
      issues：扁平复制自各关系的 issues，每项附加 comparison；
      relations：TableComparison 对象列表（与 summary["relations"] 同序）。
    """

    def __init__(self, workflow, tables, comparisons, reference=None, max_examples=20):
        self._workflow = workflow
        self._reference = reference
        self._tables = normalize_tables(tables)
        self._relations = list(comparisons)
        self._max_examples = max_examples
        self._summary = self._build_summary()
        self._issues = self._build_issues()

    def _build_summary(self):
        tables_out = {}
        for label, table in self._tables.items():
            path = str(table.path)
            tables_out[label] = {
                "path": path,
                "file": os.path.basename(path),
                "sheet": table.sheet,
            }
        relations = []
        total_false = 0
        total_missed = 0
        risk_counts = {}
        errors_out = []
        indeterminate = []
        for comparison in self._relations:
            summary = comparison.report.summary
            false_n = _num(summary.get("false_matches"))
            missed_n = _num(summary.get("missed_matches"))
            total_false += false_n
            total_missed += missed_n
            if summary.get("false_matches") is None or summary.get("missed_matches") is None:
                indeterminate.append("%s → %s" % (comparison.left, comparison.right))
            relation_risks = summary.get("risk_counts") or {}
            for code, count in relation_risks.items():
                risk_counts[code] = risk_counts.get(code, 0) + count
            relation_errors = summary.get("errors") or {}
            if relation_errors:
                errors_out.append({
                    "left": comparison.left,
                    "right": comparison.right,
                    "modes": relation_errors,
                })
            relations.append({
                "left": comparison.left,
                "right": comparison.right,
                "status": _relation_status(summary),
                "false_matches": false_n,
                "missed_matches": missed_n,
                "expected_pairs": summary.get("expected_pairs"),
                "excluded_rows": summary.get("excluded_rows"),
                "errors": relation_errors,
                "risk_counts": relation_risks,
            })
        status = "pass"
        for relation in relations:
            if _STATUS_ORDER[relation["status"]] > _STATUS_ORDER[status]:
                status = relation["status"]
        self._indeterminate = indeterminate
        return {
            "workflow": self._workflow,
            "status": status,
            "reference": self._reference,
            "table_count": len(self._tables),
            "comparison_count": len(self._relations),
            "tables": tables_out,
            "false_matches": total_false,
            "missed_matches": total_missed,
            "risk_counts": risk_counts,
            "errors": errors_out,
            "relations": relations,
        }

    def _build_issues(self):
        issues = []
        for comparison in self._relations:
            for issue in comparison.issues:
                copied = dict(issue)
                copied["comparison"] = {"left": comparison.left, "right": comparison.right}
                issues.append(copied)
        return issues

    @property
    def summary(self):
        return self._summary

    @property
    def issues(self):
        return self._issues

    @property
    def relations(self):
        return self._relations

    @property
    def workflow(self):
        return self._workflow

    @property
    def reference(self):
        return self._reference

    @property
    def status(self):
        return self._summary["status"]

    def to_dict(self):
        """返回 {summary, issues, relations}。"""
        return {
            "summary": self._summary,
            "issues": self._issues,
            "relations": [c.to_dict() for c in self._relations],
        }

    def to_json(self):
        """返回合法中文 JSON 字符串（ensure_ascii=False，不允许 NaN）。"""
        return json.dumps(self.to_dict(), ensure_ascii=False, allow_nan=False, default=str)

    def show(self):
        """向 stdout 打印可读的中文报告，并返回同样的文本。"""
        summary = self._summary
        lines = ["KeyLens 多表审计结果", "=" * 40]
        lines.append("工作流：%s —— %s" % (
            self._workflow, _WORKFLOW_TEXT.get(self._workflow, self._workflow)))
        lines.append("表数量：%d（%s）" % (
            summary["table_count"], "、".join(summary["tables"])))
        lines.append("比较数量：%d" % summary["comparison_count"])
        if self._workflow == "baseline":
            lines.append("基准表：%s" % self._reference)
        lines.append("总状态：%s（%s）" % (
            summary["status"], _STATUS_TEXT.get(summary["status"], summary["status"])))
        lines.append("匹配异常合计：错配 %d，漏配 %d" % (
            summary["false_matches"], summary["missed_matches"]))
        if self._indeterminate:
            lines.append("注意：%s 的比较模式全部不可用，其错配/漏配按 0 计入合计"
                         % "、".join(self._indeterminate))
        lines.append("风险计数合计：%s" % _risk_text(summary["risk_counts"]))

        lines.append("")
        lines.append("── 各比较摘要 ──")
        for relation, comparison in zip(summary["relations"], self._relations):
            raw = comparison.report.summary
            false_n = raw.get("false_matches")
            missed_n = raw.get("missed_matches")
            if false_n is None or missed_n is None:
                match_text = "错配/漏配无法判定"
            else:
                match_text = "错配 %d，漏配 %d" % (false_n, missed_n)
            error_text = "｜模式错误 %d 个" % len(relation["errors"]) if relation["errors"] else ""
            lines.append(
                "[%s → %s] %s（%s）｜%s｜预期配对 %s，排除 %s｜风险 %s%s"
                % (relation["left"], relation["right"],
                   relation["status"], _STATUS_TEXT.get(relation["status"], relation["status"]),
                   match_text, relation["expected_pairs"], relation["excluded_rows"],
                   _risk_text(relation["risk_counts"]), error_text))

        samples = []
        total_issues = 0
        for comparison in self._relations:
            total_issues += len(comparison.issues)
        for comparison in self._relations:
            for issue in comparison.issues:
                if len(samples) < self._max_examples:
                    samples.append((comparison, issue))
        if samples:
            lines.append("")
            lines.append("── 异常/风险样例 ──")
            for number, (comparison, issue) in enumerate(samples, 1):
                label = _CODE_LABEL.get(issue["code"], issue["code"])
                mode_text = "、".join(issue["modes"]) or "无"
                lines.append("%d. [%s] %s ｜ %s → %s ｜ 模式: %s"
                             % (number, label, issue["code"], comparison.left,
                                comparison.right, mode_text))
                for prefix, side in (("左", issue["left"]), ("右", issue["right"])):
                    if side is not None:
                        lines.append("   %s: %s/%s/%s  值=%r  显示=%r"
                                     % (prefix, side["file"], side["sheet"],
                                        side["coordinate"], side["value"], side["display"]))
                lines.append("   原因: %s" % issue["reason"])
        if total_issues > len(samples):
            lines.append("（示例较多，仅显示前 %d 条，共 %d 条；完整列表见 to_dict()/to_json()）"
                         % (len(samples), total_issues))

        if summary["errors"]:
            lines.append("")
            lines.append("── 比较错误（部分模式不可用）──")
            for item in summary["errors"]:
                lines.append("[%s → %s]" % (item["left"], item["right"]))
                for name, message in item["modes"].items():
                    lines.append("  %s: %s" % (name, message))

        text = "\n".join(lines)
        print(text)
        return text


def _comparison_reader(key, max_examples):
    """Pair auditor with a lazy workbook cache scoped to one workflow call.

    Cache only the source preparation, never comparison-specific group IDs,
    reports, or a process-global workbook cache. Lazy lookup retains fail-fast
    order. An invalid table is sent to the reader instead of turning its
    invalid sheet/path into a cache key that could match a valid one.
    """
    prepared = {}

    def get(table):
        path, sheet = table.path, table.sheet
        if not isinstance(path, (str, os.PathLike)) or type(sheet) not in (str, int):
            return prepare_input(path, sheet, key)
        identity = (os.fspath(path), str(path), type(sheet), sheet)
        if identity not in prepared:
            prepared[identity] = prepare_input(path, sheet, key)
        return prepared[identity]

    def compare_pair(left, right):
        return _audit_from_inputs(read_prepared(get(left), get(right), key), max_examples)

    return compare_pair


def audit_baseline(tables, *, reference, key, max_examples=20):
    """基准对比：每个非基准表按输入顺序与基准表比较，返回 MultiTableReport。

    参数：
      tables：Mapping[str, TableLike]，至少 2 张表，保留插入顺序；
      reference：基准表标签，必须是 tables 的键之一；
      key：键列标头名（非空字符串）；
      max_examples：每类示例上限（非负整数；0 表示不列示例）。

    对每个非基准表按输入顺序比较；左标签=基准，右标签=候选。
    同一工作簿路径和工作表在本次调用内仅准备一次，下一次调用重新读取。

    异常：
      ValueError：入参非法（表集合、标签、基准、key、max_examples）；
      FileNotFoundError：工作簿文件不存在（由旧 audit 校验）。
    """
    normalized = normalize_tables(tables)
    key = _check_key(key)
    _check_max_examples(max_examples)
    if not isinstance(reference, str) or not reference.strip():
        raise ValueError("reference must be a non-empty string table label, got %r"
                         % (reference,))
    if reference not in normalized:
        raise ValueError("reference %r is not among the table labels %s"
                         % (reference, list(normalized)))
    ref_table = normalized[reference]
    audit_pair = _comparison_reader(key, max_examples)
    comparisons = []
    for label, table in normalized.items():
        if label == reference:
            continue
        report = audit_pair(ref_table, table)
        comparisons.append(TableComparison(reference, label, report))
    return MultiTableReport("baseline", normalized, comparisons,
                            reference=reference, max_examples=max_examples)


def audit_all_pairs(tables, *, key, max_examples=20):
    """全表两两对比：按映射顺序取所有 i<j 唯一无序对，返回 MultiTableReport。

    左=较早表、右=较晚表。各表只准备一次，各关系的组号与报告独立计算。
    reference 为 None。

    参数与异常同 audit_baseline（无 reference 参数）。
    """
    normalized = normalize_tables(tables)
    key = _check_key(key)
    _check_max_examples(max_examples)
    labels = list(normalized)
    audit_pair = _comparison_reader(key, max_examples)
    comparisons = []
    for i, left_label in enumerate(labels):
        left_table = normalized[left_label]
        for right_label in labels[i + 1:]:
            right_table = normalized[right_label]
            report = audit_pair(left_table, right_table)
            comparisons.append(TableComparison(left_label, right_label, report))
    return MultiTableReport("all_pairs", normalized, comparisons,
                            max_examples=max_examples)
