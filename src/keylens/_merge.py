# -*- coding: utf-8 -*-
"""keylens._merge — 最终合并结果验收：verify_merge / MergeReport。

把原始多源表在显示键上的指定 join 结果与最终结果工作簿对照：

* 每个源与结果都按 openpyxl 读取非全空数据行，保留原始行号、坐标、值、
  类型与格式证据；键单元格由 _reader._classify 判定 kind/risk。
* 所有源行与结果行的显示组 ID 只由 _native.labels 计算一次；未知键 id 为 0
  并被排除，空白键每行获得唯一正 ID（因此源空白不贡献乘积、结果空白算多余）。
* 键层面重数由 _native.merge_counts 给出；传入 columns 时，再按显示键与
  规范化投影值 multiset 逐行比较，配对失败的 missing/extra 记为值变更。
* 风险码（六类未知键风险）只作提示，计入 risk_counts 与风险 issue，不参与
  确定差异；确定问题为 MERGE_MISSING_ROW / MERGE_EXTRA_ROW /
  MERGE_VALUE_MISMATCH。

状态：missing/extra/key_missing/key_extra 任一 > 0 → fail；否则有排除行或
风险 → review；否则 pass。
"""
from __future__ import annotations

import datetime as _dt
import json
import math
import os
from collections import Counter
from collections.abc import Mapping
from decimal import Decimal
from itertools import product

from openpyxl import load_workbook

from . import _native
from ._reader import (
    _check_input_path,
    _key_row,
    _sheet_layout,
    _json_safe,
    _resolve_sheet,
)
from ._report import (
    _CODE_LABEL,
    _RISK_TEXT,
    _check_key,
    _check_max_examples,
    _display_of,
)
from ._tables import Table

__all__ = ["MergeReport", "verify_merge"]

CELL_RISK_CODES = (
    "PRECISION_RISK",
    "DATE_RISK",
    "FORMULA",
    "EXCEL_ERROR",
    "UNSUPPORTED_FORMAT",
    "MERGED_CELL",
)

_STATUS_TEXT = {"pass": "通过", "review": "需复核", "fail": "不通过"}
_MERGE_LABELS = {
    "MERGE_MISSING_ROW": "缺行",
    "MERGE_EXTRA_ROW": "多余行",
    "MERGE_VALUE_MISMATCH": "值不一致",
}


# ---------------------------------------------------------------- 入参校验

def _normalize_table(value, name):
    if isinstance(value, Table):
        return value
    if isinstance(value, (str, os.PathLike)):
        return Table(value, 0)
    raise ValueError("%s must be a Table, str, or path-like, got %s"
                     % (name, type(value).__name__))


def _normalize_sources(sources):
    if not isinstance(sources, Mapping):
        raise ValueError("sources must be a Mapping, got %s" % type(sources).__name__)
    if len(sources) < 1:
        raise ValueError("sources must contain at least 1 entry, got %d" % len(sources))
    normalized = {}
    for label, value in sources.items():
        if not isinstance(label, str) or not label.strip():
            raise ValueError("source label must be a non-empty string, got %r" % (label,))
        normalized[label] = _normalize_table(value, "source %r" % (label,))
    return normalized


def _normalize_columns(columns, sources):
    """校验 columns，返回保持插入顺序的 {输出列: (源标签, 源列)} 或 None。"""
    if columns is None:
        return None
    if not isinstance(columns, Mapping):
        raise ValueError("columns must be a Mapping, got %s" % type(columns).__name__)
    normalized = {}
    for out_name, spec in columns.items():
        if not isinstance(out_name, str) or not out_name.strip():
            raise ValueError("output column name must be a non-empty string, got %r"
                             % (out_name,))
        if not isinstance(spec, (tuple, list)) or len(spec) != 2:
            raise ValueError(
                "columns[%r] must be a (source_label, source_column) pair, got %r"
                % (out_name, spec))
        label, source_col = spec
        if not isinstance(label, str) or not label.strip():
            raise ValueError("columns[%r] source label must be a non-empty string, got %r"
                             % (out_name, label))
        if label not in sources:
            raise ValueError("columns[%r] refers to unknown source label %r (available: %s)"
                             % (out_name, label, list(sources)))
        if not isinstance(source_col, str) or not source_col.strip():
            raise ValueError("columns[%r] source column must be a non-empty string, got %r"
                             % (out_name, source_col))
        normalized[out_name] = (label, source_col)
    return normalized


# ---------------------------------------------------------------- 读取与证据

def _find_header_column(header, name, fname, sheet_title):
    matches = []
    for idx, val in enumerate(header, start=1):
        if val is not None and str(val) == name:
            matches.append(idx)
    if not matches:
        raise ValueError("column '%s' not found in the header row of sheet '%s' in %s"
                         % (name, sheet_title, fname))
    if len(matches) > 1:
        raise ValueError("header column '%s' is duplicated in sheet '%s' of %s"
                         % (name, sheet_title, fname))
    return matches[0]


def _find_projection_column(header, candidates, out_name, fname, sheet_title):
    for candidate in candidates:
        matches = [idx for idx, val in enumerate(header, start=1)
                   if val is not None and str(val) == candidate]
        if matches:
            if len(matches) > 1:
                raise ValueError("header column '%s' is duplicated in sheet '%s' of %s"
                                 % (candidate, sheet_title, fname))
            return matches[0]
    raise ValueError("column '%s' (projection %r) not found in the header row of sheet '%s' in %s"
                     % (candidates[0], out_name, sheet_title, fname))


def _read_table(table, key_name, projected):
    """读取一张工作簿的非全空数据行与键/投影证据。

    projected 是 [(输出列名, 候选列名序列), ...]，按输出列顺序；source 只给
    源列名，result 依次尝试输出列名与源列名。
    """
    _check_input_path(table.path)
    path = table.path
    fname = os.path.basename(str(path))
    try:
        wb = load_workbook(path, data_only=False)
    except FileNotFoundError:
        raise
    except Exception as exc:  # BadZipFile / corrupt / unsupported -> ValueError
        raise ValueError("cannot open %s as an .xlsx workbook: %s: %s"
                         % (fname, type(exc).__name__, exc)) from exc
    try:
        ws = _resolve_sheet(wb, table.sheet, fname)
        header, kept_rows, anchors = _sheet_layout(ws)
        key_names = key_name if isinstance(key_name, (tuple, list)) else (key_name,)
        key_cols = [_find_header_column(header, name, fname, ws.title)
                    for name in key_names]
        projected_cols = {}
        for out_name, candidates in projected:
            if isinstance(candidates, str):
                candidates = (candidates,)
            projected_cols[out_name] = _find_projection_column(
                header, tuple(candidates), out_name, fname, ws.title)

        rows = []
        for r in kept_rows:
            record = _key_row(ws, r, key_cols, header, anchors, fname)
            record.update(row=r, display=_display_of(record), values={}, proj_raw={})
            for out_name, col_idx in projected_cols.items():
                pcell = ws.cell(row=r, column=col_idx)
                record["proj_raw"][out_name] = pcell.value
                record["values"][out_name] = _json_safe(pcell.value)
            rows.append(record)
        return {
            "path": str(path),
            "file": fname,
            "sheet_arg": table.sheet,
            "sheet_title": ws.title,
            "rows": rows,
        }
    finally:
        wb.close()


def _evidence(row):
    return {
        "file": row["file"],
        "sheet": row["sheet"],
        "coordinate": row["coordinate"],
        "row": row["row"],
        "value": row["value"],
        "data_type": row["data_type"],
        "number_format": row["number_format"],
        "display": row["display"],
        "kind": row["kind"],
        "risk": row["risk"],
        "values": dict(row["values"]),
        "components": list(row.get("components", ())),
    }


# ---------------------------------------------------------------- 投影值规范化

def _canonical(value):
    """规范化投影值：None 独立、bool≠int、整值 int/float 相等、其他 float 用
    Decimal(str(v))、日期 iso 与字符串区分、其余按 JSON 规范化。
    """
    if value is None:
        return ("none",)
    if isinstance(value, bool):
        return ("bool", value)
    if isinstance(value, int):
        return ("num", Decimal(value))
    if isinstance(value, float):
        if math.isnan(value):
            return ("float", "nan")
        if math.isinf(value):
            return ("float", "inf" if value > 0 else "-inf")
        if value.is_integer():
            return ("num", Decimal(int(value)))
        return ("num", Decimal(str(value)))
    if isinstance(value, Decimal):
        if value.is_nan():
            return ("float", "nan")
        if value.is_infinite():
            return ("float", "inf" if value > 0 else "-inf")
        return ("num", value)
    if isinstance(value, (_dt.datetime, _dt.date, _dt.time)):
        return ("date", type(value).__name__, value.isoformat())
    if isinstance(value, _dt.timedelta):
        return ("timedelta", str(value))
    if isinstance(value, str):
        return ("str", value)
    if isinstance(value, (list, tuple)):
        return ("list", tuple(_canonical(item) for item in value))
    if isinstance(value, dict):
        items = tuple(sorted(
            ((str(k), _canonical(v)) for k, v in value.items()),
            key=lambda pair: pair[0]))
        return ("dict", items)
    if hasattr(value, "item"):
        try:
            inner = value.item()
        except Exception:
            inner = value
        if inner is not value:
            return _canonical(inner)
    safe = _json_safe(value)
    if safe is None:
        return ("none",)
    if isinstance(safe, str):
        return ("other", safe)
    return _canonical(safe)


# ---------------------------------------------------------------- 期望/实际计数

class _ProjectionProduct:
    """Factor a key's expected signatures by source; never materialize their product.

    Source projections own disjoint output positions. Therefore the multiplicity
    of one output tuple is the product of the multiplicities of its projections.
    A missing side of an outer join supplies one all-null projection. The Blood
    kernel determines whether the key participates and supplies its row count.
    """

    def __init__(self, gid, labels, per_source, positions, source_group_rows, n_out):
        self.axes = []
        self.n_out = n_out
        for label in labels:
            names = [out for out, _ in per_source[label]]
            freqs = Counter()
            reps = {}
            for row in source_group_rows[label].get(gid, ()):
                part = tuple(_canonical(row["proj_raw"][out]) for out in names)
                freqs[part] += 1
                reps.setdefault(part, row)
            if not freqs:
                freqs[(_canonical(None),) * len(names)] = 1
            self.axes.append((label, positions[label], names, freqs, reps))

    def count(self, sig):
        count = 1
        for _, pos, _, freqs, _ in self.axes:
            count *= freqs.get(tuple(sig[i] for i in pos), 0)
            if not count:
                break
        return count

    def deficits(self, actual):
        # Called only for evidence. Stop once the bounded examples are full.
        # Each skipped fully matched signature accounts for an actual XLSX row.
        for parts in product(*(sorted(freqs) for _, _, _, freqs, _ in self.axes)):
            tokens = [None] * self.n_out
            count = 1
            for (_, pos, _, freqs, _), part in zip(self.axes, parts):
                for i, value in zip(pos, part):
                    tokens[i] = value
                count *= freqs[part]
            sig = tuple(tokens)
            count -= actual.get(sig, 0)
            if count > 0:
                yield sig, count

    def evidence(self, sig):
        sources, raw = {}, {}
        for label, pos, names, _, reps in self.axes:
            row = reps.get(tuple(sig[i] for i in pos))
            if row is not None:
                sources[label] = _evidence(row)
            for name in names:
                raw[name] = None if row is None else row["values"][name]
        return sources, raw


def _after_offset(items, offset):
    """Skip a number of rows in a stream of (signature, multiplicity) pairs."""
    for sig, count in items:
        if offset >= count:
            offset -= count
        else:
            yield sig, count - offset
            offset = 0


def _actual_group(gid, output_cols, result_group_rows):
    rows = result_group_rows.get(gid, [])
    counter = Counter()
    raw_by_sig = {}
    rep_by_sig = {}
    for row in rows:
        sig = tuple(_canonical(row["proj_raw"][out]) for out in output_cols)
        counter[sig] += 1
        if sig not in raw_by_sig:
            raw_by_sig[sig] = {out: row["values"][out] for out in output_cols}
            rep_by_sig[sig] = row
    return counter, raw_by_sig, rep_by_sig


# ---------------------------------------------------------------- issue 构造

def _make_issue(code, reason, key, count, sources, result,
                expected_values=None, actual_values=None):
    return {
        "code": code,
        "reason": reason,
        "key": key,
        "count": count,
        "sources": sources,
        "result": result,
        "expected_values": dict(expected_values or {}),
        "actual_values": dict(actual_values or {}),
    }


def _emit(issues, emitted, code, issue, max_examples):
    if emitted.get(code, 0) >= max_examples:
        return
    emitted[code] = emitted.get(code, 0) + 1
    issues.append(issue)


def _sources_from_rows(row_map):
    return {label: _evidence(row) for label, row in row_map.items()}


# ---------------------------------------------------------------- 报告类

class MergeReport:
    """一次合并结果验收的结果。

    属性 summary / issues / status；方法 to_dict() / to_json() / show()。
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

    @property
    def status(self):
        return self._summary["status"]

    def to_dict(self):
        """返回 {summary, issues}。"""
        return {"summary": self._summary, "issues": self._issues}

    def to_json(self):
        """返回合法中文 JSON 字符串（ensure_ascii=False，不允许 NaN）。"""
        return json.dumps(self.to_dict(), ensure_ascii=False,
                          allow_nan=False, default=str)

    def show(self):
        """向 stdout 打印可读的中文报告，并返回同样的文本。"""
        summary = self._summary
        lines = ["KeyLens 合并结果验收", "=" * 40]
        lines.append("工作流：%s（join=%s）" % (summary["workflow"], summary["join"]))
        lines.append("状态：%s（%s）" % (
            summary["status"], _STATUS_TEXT.get(summary["status"], summary["status"])))
        lines.append("键列：%s；结果键列：%s" % (summary["key"], summary["result_key"]))
        lines.append("源表 %d 张：" % summary["source_count"])
        for label, side in summary["sources"].items():
            lines.append("  %s：%s / %s（%d 行）" % (
                label, side["file"], side["sheet"], side["rows"]))
        result_side = summary["result"]
        lines.append("结果表：%s / %s（%d 行）" % (
            result_side["file"], result_side["sheet"], result_side["rows"]))
        lines.append("期望行数：%d；实际行数：%d；成功配对：%d" % (
            summary["expected_rows"], summary["actual_rows"], summary["matched_rows"]))
        lines.append("缺失行：%d；多余行：%d；键缺失：%d；键多余：%d" % (
            summary["missing_rows"], summary["extra_rows"],
            summary["key_missing_rows"], summary["key_extra_rows"]))
        lines.append("值变更：%d；键不一致分组：%d；排除源行：%d；排除结果行：%d" % (
            summary["value_changes"], summary["key_mismatch_groups"],
            summary["excluded_source_rows"], summary["excluded_result_rows"]))
        if summary["columns"]:
            col_text = "、".join(
                "%s ← %s.%s" % (out, pair[0], pair[1])
                for out, pair in summary["columns"].items())
            lines.append("投影列：%s" % col_text)
        else:
            lines.append("投影列：无（仅校验键与重数）")
        risk_counts = summary.get("risk_counts") or {}
        if risk_counts:
            lines.append("风险计数：%s" % "、".join(
                "%s×%d" % (_CODE_LABEL.get(code, code), count)
                for code, count in risk_counts.items()))
        else:
            lines.append("风险计数：无")
        if self._issues:
            lines.append("")
            lines.append("── 问题与风险示例（%d 条）──" % len(self._issues))
            for number, issue in enumerate(self._issues, 1):
                label = _MERGE_LABELS.get(
                    issue["code"], _CODE_LABEL.get(issue["code"], issue["code"]))
                lines.append("%d. [%s] %s ｜ 键=%r ｜ 数量=%d" % (
                    number, label, issue["code"], issue["key"], issue["count"]))
                lines.append("   原因: %s" % issue["reason"])
                for src_label, ev in issue["sources"].items():
                    lines.append(
                        "   源[%s]: %s/%s/%s 行%d 值=%r 显示=%r 类型=%s 格式=%s 风险=%s" % (
                            src_label, ev["file"], ev["sheet"], ev["coordinate"],
                            ev["row"], ev["value"], ev["display"], ev["data_type"],
                            ev["number_format"], ev["risk"]))
                if issue["result"] is not None:
                    ev = issue["result"]
                    lines.append(
                        "   结果: %s/%s/%s 行%d 值=%r 显示=%r 类型=%s 格式=%s 风险=%s" % (
                            ev["file"], ev["sheet"], ev["coordinate"], ev["row"],
                            ev["value"], ev["display"], ev["data_type"],
                            ev["number_format"], ev["risk"]))
                if issue["expected_values"] or issue["actual_values"]:
                    lines.append("   期望值: %r ｜ 实际值: %r" % (
                        issue["expected_values"], issue["actual_values"]))
        else:
            lines.append("")
            lines.append("无问题或风险示例。")
        if summary.get("errors"):
            lines.append("")
            lines.append("── 错误 ──")
            for name, message in summary["errors"].items():
                lines.append("  %s: %s" % (name, message))
        text = "\n".join(lines)
        print(text)
        return text


# ---------------------------------------------------------------- 入口

def verify_merge(sources, result, *, key, result_key=None, columns=None,
                 join="inner", max_examples=20):
    """验收最终工作簿是否按显示键、指定连接方式及可选投影列反映原始多源表。

    参数：
      sources：Mapping[str, TableLike]，至少 1 张源表，标签保留插入顺序；
      result：结果工作簿（Table 或路径）；
      key：各源共用的键列名，或按顺序给出的复合键列名；
      result_key：结果工作簿键列名；None 表示与 key 同名；
      columns：None 或 {输出列: (源标签, 源列)}；
      join：inner、left、right、outer、left_anti 或 right_anti；
      max_examples：每类示例上限（非负整数；0 表示不列示例）。

    异常：入参非法或工作簿读取失败抛 ValueError；文件不存在抛
    FileNotFoundError。
    """
    normalized_sources = _normalize_sources(sources)
    result_table = _normalize_table(result, "result")
    key = _check_key(key)
    if result_key is None:
        effective_result_key = key
    else:
        effective_result_key = _check_key(result_key)
        key_parts = (key,) if isinstance(key, str) else key
        result_parts = ((effective_result_key,) if isinstance(effective_result_key, str)
                        else effective_result_key)
        if len(key_parts) != len(result_parts):
            raise ValueError("result_key must have the same number of columns as key")
    if join not in ("inner", "left", "right", "outer", "left_anti", "right_anti"):
        raise ValueError("unsupported join %r" % (join,))
    if join in ("left_anti", "right_anti") and len(normalized_sources) < 2:
        raise ValueError("anti joins require at least two source tables")
    if join != "inner" and len(normalized_sources) < 2:
        raise ValueError("non-inner joins require at least two source tables")
    _check_max_examples(max_examples)
    normalized_columns = _normalize_columns(columns, normalized_sources)
    labels = list(normalized_sources)

    output_cols = list(normalized_columns) if normalized_columns is not None else []
    per_source = {label: [] for label in labels}
    positions = {label: [] for label in labels}
    if normalized_columns is not None:
        for pos, out_name in enumerate(output_cols):
            label, source_col = normalized_columns[out_name]
            positions[label].append(pos)
            per_source[label].append((out_name, source_col))
    result_projected = []
    if normalized_columns is not None:
        for out_name in output_cols:
            _label, source_col = normalized_columns[out_name]
            result_projected.append((out_name, (out_name, source_col)))
    columns_summary = {
        out_name: [label, source_col]
        for out_name, (label, source_col) in (normalized_columns or {}).items()
    }

    sources_info = []
    for label in labels:
        table = normalized_sources[label]
        projected = [(out_name, (source_col,))
                     for out_name, source_col in per_source[label]]
        info = _read_table(table, key, projected)
        sources_info.append((label, table, info))
    result_info = _read_table(result_table, effective_result_key, result_projected)

    # 所有源行 + 结果行一次性计算显示组 ID（id 0 = 不可判定；空白行唯一正 ID）
    cells = []
    table_ids = []
    for si, (_label, _table, info) in enumerate(sources_info):
        for row in info["rows"]:
            cells.append({"kind": row["kind"], "digits": row["digits"],
                          "width": row["width"]})
            table_ids.append(si)
    for row in result_info["rows"]:
        cells.append({"kind": row["kind"], "digits": row["digits"],
                      "width": row["width"]})
        table_ids.append(len(sources_info))
    ids = _native.labels(cells)
    if len(ids) != len(cells):
        raise _native.NativeError("labels returned %d ids for %d cells"
                                  % (len(ids), len(cells)))
    merge_ids = []
    pos = 0
    for _label, _table, info in sources_info:
        for row in info["rows"]:
            did = ids[pos]
            pos += 1
            # 源空白键不贡献期望：在归并计数中按 0 处理（仍保留原始证据）。
            row["display_id"] = 0 if row["kind"] == "blank" else did
            merge_ids.append(row["display_id"])
    for row in result_info["rows"]:
        did = ids[pos]
        pos += 1
        row["display_id"] = did  # 结果空白键保留唯一正 ID，算多余行。
        merge_ids.append(did)
    counts = _native.merge_counts(merge_ids, table_ids, len(sources_info), join=join)
    groups = counts["groups"]

    group_display = {}
    source_group_rows = {label: {} for label in labels}
    result_group_rows = {}
    for label, _table, info in sources_info:
        container = source_group_rows[label]
        for row in info["rows"]:
            gid = row["display_id"]
            if gid <= 0:
                continue
            if gid not in group_display:
                group_display[gid] = row["display"]
            container.setdefault(gid, []).append(row)
    for row in result_info["rows"]:
        gid = row["display_id"]
        if gid <= 0:
            continue
        if gid not in group_display:
            group_display[gid] = row["display"]
        result_group_rows.setdefault(gid, []).append(row)

    excluded_source_rows = sum(
        1 for _label, _table, info in sources_info
        for row in info["rows"] if row["display_id"] == 0)
    excluded_result_rows = sum(
        1 for row in result_info["rows"] if row["display_id"] == 0)
    key_mismatch_groups = sum(
        1 for g in range(1, len(groups)) if groups[g][0] != groups[g][1])

    issues = []
    emitted = {}
    key_missing_rows = counts["missing_rows"]
    key_extra_rows = counts["extra_rows"]

    if normalized_columns is None:
        missing_rows = key_missing_rows
        extra_rows = key_extra_rows
        value_changes = 0
        for g in range(1, len(groups)):
            expected_n, actual_n = groups[g]
            display = group_display.get(g)
            if expected_n > actual_n:
                count = expected_n - actual_n
                row_map = {}
                for label in labels:
                    rows = source_group_rows[label].get(g, [])
                    if rows:
                        row_map[label] = rows[0]
                _emit(issues, emitted, "MERGE_MISSING_ROW", _make_issue(
                    "MERGE_MISSING_ROW",
                    "按显示键应有 %d 行，结果只有 %d 行，缺少 %d 行"
                    % (expected_n, actual_n, count),
                    display, count, _sources_from_rows(row_map), None),
                    max_examples)
            elif actual_n > expected_n:
                count = actual_n - expected_n
                result_rows = result_group_rows.get(g, [])
                result_ev = _evidence(result_rows[0]) if result_rows else None
                _emit(issues, emitted, "MERGE_EXTRA_ROW", _make_issue(
                    "MERGE_EXTRA_ROW",
                    "按显示键期望 %d 行，结果有 %d 行，多出 %d 行"
                    % (expected_n, actual_n, count),
                    display, count, {}, result_ev),
                    max_examples)
    else:
        missing_rows = 0
        extra_rows = 0
        value_changes = 0
        n_out = len(output_cols)
        for g in range(1, len(groups)):
            expected_n, actual_n = groups[g]
            if expected_n == 0 and actual_n == 0:
                continue
            display = group_display.get(g)
            model = (_ProjectionProduct(g, labels, per_source, positions, source_group_rows, n_out)
                     if expected_n else None)
            actual, actual_values, actual_reps = _actual_group(g, output_cols, result_group_rows)
            matched = 0
            excess = {}
            for sig, count in actual.items():
                common = min(count, model.count(sig)) if model is not None else 0
                matched += common
                if count > common:
                    excess[sig] = count - common
            missing_total = expected_n - matched
            extra_total = actual_n - matched
            changes = min(missing_total, extra_total)
            missing_rows += missing_total
            extra_rows += extra_total
            value_changes += changes

            def room(code):
                return emitted.get(code, 0) < max_examples

            if not max_examples:
                continue
            extras = sorted(excess.items())
            if changes and room("MERGE_VALUE_MISMATCH"):
                deficits = model.deficits(actual)
                extras_iter = iter(extras)
                msig, need = next(deficits)
                xsig, over = next(extras_iter)
                while room("MERGE_VALUE_MISMATCH"):
                    take = min(need, over)
                    sources_ev, expected_values = model.evidence(msig)
                    _emit(issues, emitted, "MERGE_VALUE_MISMATCH", _make_issue(
                        "MERGE_VALUE_MISMATCH", "该显示键下投影值与源不一致，配对 %d 行" % take,
                        display, take, sources_ev, _evidence(actual_reps[xsig]),
                        expected_values, actual_values[xsig]), max_examples)
                    need -= take
                    over -= take
                    if not room("MERGE_VALUE_MISMATCH"):
                        break
                    if not over:
                        xsig, over = next(extras_iter, (None, 0))
                        if not over:
                            break
                    if not need:
                        msig, need = next(deficits, (None, 0))
                        if not need:
                            break
            if missing_total > changes and room("MERGE_MISSING_ROW"):
                for sig, n in _after_offset(model.deficits(actual), changes):
                    sources_ev, expected_values = model.evidence(sig)
                    _emit(issues, emitted, "MERGE_MISSING_ROW", _make_issue(
                        "MERGE_MISSING_ROW", "该显示键的投影签名在结果中缺少 %d 行" % n,
                        display, n, sources_ev, None, expected_values, {}), max_examples)
                    if not room("MERGE_MISSING_ROW"):
                        break
            if extra_total > changes and room("MERGE_EXTRA_ROW"):
                for sig, n in _after_offset(extras, changes):
                    _emit(issues, emitted, "MERGE_EXTRA_ROW", _make_issue(
                        "MERGE_EXTRA_ROW", "该显示键的投影签名在结果中多出 %d 行" % n,
                        display, n, {}, _evidence(actual_reps[sig]),
                        {}, actual_values[sig]), max_examples)
                    if not room("MERGE_EXTRA_ROW"):
                        break

    # 未知键风险：计入 risk_counts，按风险码汇总为风险 issue（限量），
    # 不计入确定差异。
    risk_counts = {}
    risk_stats = {}
    for label, _table, info in sources_info:
        for row in info["rows"]:
            risks = ([part["risk"] for part in row.get("components", ()) if part["risk"]]
                     if len(row.get("components", ())) > 1 else [row["risk"]])
            for risk in risks:
                if not risk:
                    continue
                risk_counts[risk] = risk_counts.get(risk, 0) + 1
                stat = risk_stats.get(risk)
                if stat is None:
                    stat = risk_stats[risk] = {
                        "count": 0, "key": row["display"],
                        "sources": {}, "result": None,
                    }
                stat["count"] += 1
                stat["sources"].setdefault(label, row)
    for row in result_info["rows"]:
        risks = ([part["risk"] for part in row.get("components", ()) if part["risk"]]
                 if len(row.get("components", ())) > 1 else [row["risk"]])
        for risk in risks:
            if not risk:
                continue
            risk_counts[risk] = risk_counts.get(risk, 0) + 1
            stat = risk_stats.get(risk)
            if stat is None:
                stat = risk_stats[risk] = {
                    "count": 0, "key": row["display"],
                    "sources": {}, "result": None,
                }
            stat["count"] += 1
            if stat["result"] is None:
                stat["result"] = row
    for risk in sorted(risk_stats):
        stat = risk_stats[risk]
        if risk not in CELL_RISK_CODES:
            continue
        _emit(issues, emitted, risk, _make_issue(
            risk, "%s（共 %d 行，已排除出确定判定）"
            % (_RISK_TEXT.get(risk, risk), stat["count"]),
            stat["key"], stat["count"],
            _sources_from_rows(stat["sources"]),
            _evidence(stat["result"]) if stat["result"] is not None else None),
            max_examples)

    if missing_rows > 0 or extra_rows > 0 or key_missing_rows > 0 or key_extra_rows > 0:
        status = "fail"
    elif excluded_source_rows > 0 or excluded_result_rows > 0 or risk_counts:
        status = "review"
    else:
        status = "pass"

    sources_summary = {}
    for label, table, info in sources_info:
        sources_summary[label] = {
            "path": info["path"],
            "file": info["file"],
            "sheet": table.sheet,
            "rows": len(info["rows"]),
        }
    result_summary = {
        "path": result_info["path"],
        "file": result_info["file"],
        "sheet": result_table.sheet,
        "rows": len(result_info["rows"]),
    }
    expected_rows = counts["expected_rows"]
    actual_rows = counts["actual_rows"]
    summary = {
        "workflow": "merge_result",
        "status": status,
        "join": join,
        "key": key,
        "result_key": effective_result_key,
        "source_count": len(sources_info),
        "sources": sources_summary,
        "result": result_summary,
        "expected_rows": expected_rows,
        "actual_rows": actual_rows,
        "matched_rows": expected_rows - missing_rows,
        "key_missing_rows": key_missing_rows,
        "key_extra_rows": key_extra_rows,
        "missing_rows": missing_rows,
        "extra_rows": extra_rows,
        "value_changes": value_changes,
        "key_mismatch_groups": key_mismatch_groups,
        "excluded_source_rows": excluded_source_rows,
        "excluded_result_rows": excluded_result_rows,
        "columns": columns_summary,
        "risk_counts": risk_counts,
        "errors": {},
    }
    return MergeReport(summary, issues)
