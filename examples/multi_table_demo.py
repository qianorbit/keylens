# -*- coding: utf-8 -*-
"""KeyLens 多表审计演示：在临时目录生成真实 .xlsx，依次演示三种多表流程。

演示一 audit_baseline：一张标准表对两个候选表（含错配与漏配）。
演示二 audit_all_pairs：三张表两两核对（所有 i<j 表对）。
演示三 verify_merge：用真实 pandas 默认内连接生成一个有丢零/错配问题的
合并结果，并与按显示编号整理的正确结果对照验收。

所有样表都写在 tempfile.TemporaryDirectory 下，不往仓库写文件。
依赖：openpyxl（生成样表）、pandas（生成合并结果）、keylens（审计）。
用法：python examples/multi_table_demo.py
"""

from __future__ import annotations

import sys
import tempfile
from pathlib import Path

KEY = "sku"


def _cell_value(value):
    """把 numpy/pandas 标量转成 openpyxl 认识的原生 Python 类型。"""
    if hasattr(value, "item"):
        return value.item()
    return value


def _write_book(path, sheet_name, headers, rows):
    """用 openpyxl 现场生成真实 .xlsx：首行表头，数据从第二行开始。

    rows 中每项是一行，行内每项为 (值, 数字格式)；数字格式 None 表示 General。
    某行各项都为 None 时是整行空白（KeyLens 忽略完全空白行）。
    """
    from openpyxl import Workbook

    path = Path(path)
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append([str(header) for header in headers])
    for row_index, row in enumerate(rows, start=2):
        for col_index, item in enumerate(row, start=1):
            if item is None:
                continue
            value, number_format = item
            cell = ws.cell(row=row_index, column=col_index, value=_cell_value(value))
            if number_format:
                cell.number_format = number_format
    wb.save(path)
    return path


def build_baseline_books(out_dir):
    """演示一样表：一张标准表 + 两个候选表（键列 sku）。

    候选A：123 未补零（显示 123 ≠ 标准 00123，错配）；文本 00042 与标准
    显示 00042 相同，但 str 读法下与 42 不配对（漏配）。
    候选B：与标准一致，另含一行重复键（风险提示）与一行整行空白（忽略）。
    """
    out_dir = Path(out_dir)
    paths = {
        "标准表": out_dir / "baseline_reference.xlsx",
        "候选A": out_dir / "baseline_candidate_a.xlsx",
        "候选B": out_dir / "baseline_candidate_b.xlsx",
    }
    _write_book(paths["标准表"], "标准", ["sku", "name"], [
        [(123, "00000"), ("深烘咖啡豆", None)],
        [(42, "00000"), ("高山乌龙茶", None)],
        [(77, None), ("牛奶巧克力", None)],
    ])
    _write_book(paths["候选A"], "候选A", ["sku", "name"], [
        [(123, None), ("深烘咖啡豆", None)],
        [("00042", None), ("高山乌龙茶", None)],
        [(77, None), ("牛奶巧克力", None)],
    ])
    _write_book(paths["候选B"], "候选B", ["sku", "name"], [
        [(123, "00000"), ("深烘咖啡豆", None)],
        [(42, "00000"), ("高山乌龙茶", None)],
        [(77, None), ("牛奶巧克力", None)],
        [(77, None), ("牛奶巧克力（补录）", None)],
        [(None, None), (None, None)],
    ])
    return paths


def build_pair_books(out_dir):
    """演示二样表：三张同级表，键列同名 sku、业务列不同。"""
    out_dir = Path(out_dir)
    paths = {
        "华东仓": out_dir / "pairs_east.xlsx",
        "华南仓": out_dir / "pairs_south.xlsx",
        "线上店": out_dir / "pairs_online.xlsx",
    }
    _write_book(paths["华东仓"], "华东仓", ["sku", "quantity"], [
        [(123, "00000"), (120, None)],
        [(42, "00000"), (80, None)],
        [(77, None), (55, None)],
    ])
    _write_book(paths["华南仓"], "华南仓", ["sku", "city"], [
        [(123, None), ("广州", None)],
        [("00042", None), ("深圳", None)],
        [(77, None), ("佛山", None)],
    ])
    _write_book(paths["线上店"], "线上店", ["sku", "channel"], [
        [("00123", None), ("直播", None)],
        [("00042", None), ("小程序", None)],
        [(77, None), ("App", None)],
    ])
    return paths


def build_merge_books(out_dir):
    """演示三样表：两张源表 + 默认内连接结果（有问题）+ 按显示编号的正确结果。"""
    import pandas as pd

    out_dir = Path(out_dir)
    paths = {
        "订单": out_dir / "merge_orders.xlsx",
        "产品": out_dir / "merge_products.xlsx",
        "合并_默认内连接": out_dir / "merge_result_default.xlsx",
        "合并_按显示编号": out_dir / "merge_result_display.xlsx",
    }
    _write_book(paths["订单"], "订单", ["sku", "name"], [
        [(123, "00000"), ("深烘咖啡豆", None)],
        [(42, "00000"), ("高山乌龙茶", None)],
        [(77, None), ("牛奶巧克力", None)],
    ])
    _write_book(paths["产品"], "产品", ["sku", "price"], [
        [(123, None), (25.5, None)],
        [("00042", None), (18.0, None)],
        [(77, None), (12.0, None)],
    ])
    # 错误结果：真实 pandas 默认内连接。默认 read_excel 会把产品 sku 列推成
    # 数值 [123, 42, 77]，合并实际产生 3 行；结果里丢掉 00000 补零格式，
    # 显示编号变成 123/42/77（含显示错配与多余键）。
    left = pd.read_excel(paths["订单"])
    right = pd.read_excel(paths["产品"])
    merged = left.merge(right, on="sku", how="inner")
    assert len(merged) == 3, f"默认内连接应产生 3 行（123/42/77），实际 {len(merged)}"
    _write_book(paths["合并_默认内连接"], "合并结果", list(merged.columns),
                [[(value, None) for value in row] for row in merged.itertuples(index=False)])
    # 正确结果：按显示编号组合保留行（00042 与 00042、77 与 77）。
    _write_book(paths["合并_按显示编号"], "合并结果", ["sku", "name", "price"], [
        [("00042", None), ("高山乌龙茶", None), (18.0, None)],
        [(77, None), ("牛奶巧克力", None), (12.0, None)],
    ])
    return paths


def _check_status(report):
    """轻量契约检查：status 应为 pass/review/fail 之一（仅提示，不影响演示）。"""
    status = getattr(report, "status", None)
    if status not in ("pass", "review", "fail"):
        print(f"提示：status 不是 pass/review/fail 之一: {status!r}")


def _print_merge_counts(report):
    """打印合并报告的契约字段（均位于 report.summary）。"""
    summary = getattr(report, "summary", None) or {}
    names = ("expected_rows", "actual_rows", "key_missing_rows", "key_extra_rows",
             "missing_rows", "extra_rows", "value_changes",
             "excluded_source_rows", "excluded_result_rows")
    print("、".join(f"{name}={summary.get(name)}" for name in names))


def demo_baseline(out_dir):
    """演示一：audit_baseline —— 一张标准表对两个候选表，按候选顺序输出每个比较。"""
    import keylens

    paths = build_baseline_books(out_dir)
    report = keylens.audit_baseline(
        {
            "标准表": paths["标准表"],                     # 直接传路径
            "候选A": keylens.Table(paths["候选A"]),   # 也可以用 Table 包装
            "候选B": paths["候选B"],
        },
        reference="标准表",
        key=KEY,
    )
    report.show()
    print()
    print(f"status = {report.status}")
    _check_status(report)
    return report


def demo_all_pairs(out_dir):
    """演示二：audit_all_pairs —— 三张表两两核对（所有 i<j 表对）。"""
    import keylens

    paths = build_pair_books(out_dir)
    report = keylens.audit_all_pairs(
        {
            "华东仓": paths["华东仓"],
            "华南仓": keylens.Table(paths["华南仓"], sheet=0),
            "线上店": paths["线上店"],
        },
        key=KEY,
    )
    report.show()
    print()
    print(f"status = {report.status}")
    _check_status(report)
    return report


def demo_verify_merge(out_dir):
    """演示三：verify_merge —— 默认内连接结果（丢零/错配）与正确结果对照。"""
    import keylens

    paths = build_merge_books(out_dir)
    sources = {"订单": keylens.Table(paths["订单"]), "产品": paths["产品"]}
    columns = {"name": ("订单", "name"), "price": ("产品", "price")}

    wrong = keylens.verify_merge(
        sources,
        paths["合并_默认内连接"],
        key=KEY,
        result_key="sku",
        columns=columns,
        join="inner",
    )
    wrong.show()
    print()
    print(f"status = {wrong.status}")
    _print_merge_counts(wrong)
    _check_status(wrong)

    good = keylens.verify_merge(
        sources,
        paths["合并_按显示编号"],
        key=KEY,
        result_key="sku",
        columns=columns,
    )
    good.show()
    print()
    print(f"status = {good.status}")
    _print_merge_counts(good)
    _check_status(good)
    return wrong, good


def main():
    try:
        import keylens  # noqa: F401
    except ImportError:
        print("未检测到 keylens：请先安装后重跑，例如")
        print("  https://github.com/qianorbit/keylens/releases")
        print("已取得授权的用户可安装对应平台的发布 wheel，或按当前 README 使用 Blood 0.0.25 源码构建。")
        return 1
    with tempfile.TemporaryDirectory(prefix="keylens-multitable-") as tmp:
        out_dir = Path(tmp)
        print("演示一：audit_baseline —— 一张标准表对两个候选表")
        print("=" * 40)
        demo_baseline(out_dir)
        print()
        print("演示二：audit_all_pairs —— 三张表两两核对")
        print("=" * 40)
        demo_all_pairs(out_dir)
        print()
        print("演示三：verify_merge —— 默认内连接结果 vs 正确结果")
        print("=" * 40)
        demo_verify_merge(out_dir)
    print()
    print("演示完成：所有样表都在临时目录生成，未写入仓库。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
