# -*- coding: utf-8 -*-
"""KeyLens：Excel 键列一致性审计库。

用法::

    import keylens

    # 单表对
    report = keylens.audit("左表.xlsx", "右表.xlsx", key="sku")
    report.show()

    # 多表基准对比：每个候选表与基准表逐一比较
    multi = keylens.audit_baseline(
        {"基准": "基准.xlsx", "候选甲": "甲.xlsx", "候选乙": "乙.xlsx"},
        reference="基准", key="sku")
    multi.show()

    # 多表全表两两对比（值可为 str/PathLike 或显式 Table 对象）
    pairs = keylens.audit_all_pairs(
        {"甲": keylens.Table("甲.xlsx"), "乙": keylens.Table("乙.xlsx", sheet=1)},
        key="sku")

导出：
  audit, AuditReport                      单表对审计入口与结果类；
  Table                                    多表输入项（path + sheet）；
  TableComparison, MultiTableReport        单关系与多表聚合结果；
  audit_baseline, audit_all_pairs          两种多表比较工作流；
  verify_merge, MergeReport                合并校验（由 _merge 模块提供）。

底层单元格读取与比较分别由 _reader、_compare 模块实现。
"""

from ._merge import MergeReport, verify_merge
from ._impact import ImpactReport, audit_impact
from ._multi import MultiTableReport, TableComparison, audit_all_pairs, audit_baseline
from ._report import AuditReport, audit
from ._tables import Table

__all__ = [
    "AuditReport",
    "ImpactReport",
    "MergeReport",
    "MultiTableReport",
    "Table",
    "TableComparison",
    "audit",
    "audit_impact",
    "audit_all_pairs",
    "audit_baseline",
    "verify_merge",
]
