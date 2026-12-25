# -*- coding: utf-8 -*-
"""KeyLens 独立复现：只读 make_demo 已生成的样表，不生成、不覆盖输入。

三种读法各做一次真 merge（inner merge，validate="one_to_one"），断言源行对集合：
  default（pandas 默认推断）: {(2,2),(3,3),(4,4)}
  str（字符串精确比较）:                        {(2,2),(4,4)}
  display（显示值，独立明确的显示编号序列）:    {(3,3),(4,4)}

随后演示 keylens：直接调用 report.show()（不套 print）；未安装则提示并跳过。
用法：python examples/reproduce.py
"""

from __future__ import annotations

import sys
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent
LEFT = HERE / "orders.xlsx"
RIGHT = HERE / "products.xlsx"


def source_pairs(df_left, df_right):
    """标注源行号（表头第 1 行，数据从第 2 行起），按 sku 做 one_to_one 内连接，返回 (左行, 右行) 集合。"""
    left = df_left.reset_index(drop=True)
    right = df_right.reset_index(drop=True)
    left["src_row"] = left.index + 2
    right["src_row"] = right.index + 2
    merged = left.merge(right, on="sku", how="inner", validate="one_to_one", suffixes=("_L", "_R"))
    return {(int(a), int(b)) for a, b in zip(merged["src_row_L"], merged["src_row_R"])}


def main():
    if not LEFT.exists() or not RIGHT.exists():
        raise FileNotFoundError(f"请先运行 make_demo.py 生成样表: {LEFT} / {RIGHT}")

    # 读法一：default（pandas 默认推断）。pd.read_excel 直接读取后按 sku 内连接。
    left1 = pd.read_excel(LEFT)
    right1 = pd.read_excel(RIGHT)
    pairs_default = source_pairs(left1, right1)
    assert pairs_default == {(2, 2), (3, 3), (4, 4)}, f"default 读法对集合不符: {pairs_default}"
    print("PASS default 读法（数值感知）: 源行对 = {(2,2),(3,3),(4,4)}")

    # 读法二：str（字符串精确）。"42" 与 "00042" 不等，A3 不配对。
    left2 = pd.read_excel(LEFT, dtype=str)
    right2 = pd.read_excel(RIGHT, dtype=str)
    pairs_str = source_pairs(left2, right2)
    assert pairs_str == {(2, 2), (4, 4)}, f"str 读法对集合不符: {pairs_str}"
    print("PASS str 读法（字符串精确）: 源行对 = {(2,2),(4,4)}")

    # 读法三：display（显示值）。独立明确的显示编号序列，做同样的真 merge。
    # 左显示: 123@00000→"00123"，42@00000→"00042"，77→"77"
    # 右显示: 123→"123"，"00042"→"00042"，77→"77"
    left3 = pd.DataFrame({"sku": ["00123", "00042", "77"]})
    right3 = pd.DataFrame({"sku": ["123", "00042", "77"]})
    pairs_display = source_pairs(left3, right3)
    assert pairs_display == {(3, 3), (4, 4)}, f"display 读法对集合不符: {pairs_display}"
    print("PASS display 读法（显示值）: 源行对 = {(3,3),(4,4)}")

    # 演示 keylens：直接调用 report.show()（不套 print）；未安装则跳过。
    try:
        import keylens
    except ImportError:
        print("keylens 未安装：独立复现已完成；安装后重跑可看到审计输出")
        return 0
    report = keylens.audit(LEFT, RIGHT, key="sku")
    report.show()
    return 0


if __name__ == "__main__":
    sys.exit(main())
