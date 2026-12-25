# -*- coding: utf-8 -*-
"""keylens._tables — 多表审计的输入类型与规范化。

提供两样东西：

* Table：冻结 dataclass，描述一张待审计表，
  path（str 或 os.PathLike）+ sheet（工作表索引或名称，默认 0）；
* normalize_tables：把 Mapping[str, TableLike] 规范成保持插入顺序的
  dict[str, Table]。TableLike 是 Table、str 或 os.PathLike；后两者
  等价于 Table(path, sheet=0)。

校验规则（非法输入一律 ValueError）：

* tables 必须是 Mapping 且至少 2 个条目；
* 标签必须是非空字符串（保留插入顺序；重复键由 Mapping 自身排除）；
* 值必须是 Table、str 或 os.PathLike。

路径/Sheet 的内容合法性（文件存在、.xlsx 后缀、工作表名/索引）不在此
重复校验，交由旧 audit（经 _reader 读取）完成。
"""
from __future__ import annotations

import os
from collections.abc import Mapping
from dataclasses import dataclass
from typing import Union

__all__ = ["Table", "TableLike", "normalize_tables"]


@dataclass(frozen=True)
class Table:
    """一张待审计的表：工作簿路径 + 工作表（索引或名称）。"""

    path: Union[str, os.PathLike]
    sheet: Union[int, str] = 0


TableLike = Union[Table, str, os.PathLike]


def normalize_tables(tables: Mapping[str, TableLike]) -> dict[str, Table]:
    """把 Mapping[str, TableLike] 规范成保持插入顺序的 dict[str, Table]。

    非 Mapping、条目少于 2、标签为空或非字符串、值不是 Table/str/
    os.PathLike 时抛 ValueError；路径/Sheet 的内容合法性交给旧 audit。
    """
    if not isinstance(tables, Mapping):
        raise ValueError("tables must be a Mapping, got %s" % type(tables).__name__)
    if len(tables) < 2:
        raise ValueError("tables must contain at least 2 entries, got %d" % len(tables))
    normalized = {}
    for label, value in tables.items():
        if not isinstance(label, str) or not label.strip():
            raise ValueError("table label must be a non-empty string, got %r" % (label,))
        if isinstance(value, Table):
            normalized[label] = value
        elif isinstance(value, (str, os.PathLike)):
            normalized[label] = Table(value, 0)
        else:
            raise ValueError(
                "table %r must be a Table, str, or path-like, got %s"
                % (label, type(value).__name__))
    return normalized
