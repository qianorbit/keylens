# -*- coding: utf-8 -*-
"""KeyLens 样表工作簿生成器：只负责生成，不读取、不审计。

固定夹具（两表相同表头 sku,name）：
  A2  左：数值 123，数字格式 00000    右：数值 123，General
  A3  左：数值 42， 数字格式 00000    右：文本 "00042"
  A4  左：数值 77，General            右：数值 77，General

生成只依赖 openpyxl。用法：
  python examples/make_demo.py [输出目录]
"""

from __future__ import annotations

import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent

# (sku 值, name 值, sku 单元格数字格式；None 表示 General)
ORDERS_ROWS = [
    (123, "深烘咖啡豆", "00000"),
    (42, "高山乌龙茶", "00000"),
    (77, "牛奶巧克力", None),
]
PRODUCTS_ROWS = [
    (123, "深烘咖啡豆", None),
    ("00042", "高山乌龙茶", None),
    (77, "牛奶巧克力", None),
]


def write_book(path, sheet_name, rows, headers=("sku", "name")):
    """用 openpyxl 现场生成真实 .xlsx。"""
    from openpyxl import Workbook

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(list(headers))
    for sku, name, fmt in rows:
        ws.append([sku, name])
        if fmt:
            ws.cell(row=ws.max_row, column=1).number_format = fmt
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 18
    wb.save(path)
    return path


def generate(out_dir=HERE):
    """在 out_dir 下生成 orders.xlsx 与 products.xlsx，返回 (左路径, 右路径)。"""
    out_dir = Path(out_dir)
    left = write_book(out_dir / "orders.xlsx", "订单", ORDERS_ROWS)
    right = write_book(out_dir / "products.xlsx", "产品", PRODUCTS_ROWS)
    return left, right


def main(argv=None):
    out_dir = Path(argv[0]) if argv else HERE
    left, right = generate(out_dir)
    print(f"已生成左表: {left}")
    print(f"已生成右表: {right}")
    print(
        "布局: 表头 sku,name；A2 左=123(格式00000)/右=123(General)；"
        'A3 左=42(格式00000)/右="00042"(文本)；A4 左=77(General)/右=77(General)'
    )
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
