# -*- coding: utf-8 -*-
"""预筛提速回归：``mask_frame``（按唯一值算）必须和 ``mask_records``（逐行算）逐行一致。

为什么要有这个测试：预筛的行数直接决定成品表的数据量（20519/18484/2567…），
一旦新引擎和老引擎在某个边界值上判得不一样，成品表就会悄悄多几行/少几行，
没人看得出来。所以这里把「难判的值」全塞进去，逐条比对两种引擎的布尔结果。

跑法：python test_filter_fast.py
"""

import sys

import pandas as pd

import row_filter as rf

# 故意挑难判的值：前导零编号、空占位、文本日期、带时间的日期、大小写、
# 真 NaN、None、纯数字字符串、带千分位、中文
VALUES = [
    "青岛", "烟台", "青岛 ", "青岛\t", "青岛市", "qingdao", "QINGDAO",
    "否", "是", "出库", "在库", "调拨", "部分出库",
    "实验室测试", "翻新流程A", "正常在库", "",
    "-", "--", "nan", None, float("nan"),
    0, 1, 3.0, "3", "03", "0138", "138", "1,234", "1.5",
    "2026-01-05", "2026-01-05 00:00:00", "2026/1/5", "20260105",
    "2026-01-05 08:30:00", "2025-12-31 23:59:59", "2026年1月5日",
    "abc", "ABC", "abc123", "A区县仓库", "分拣中心", "区县库",
]

CASES = [
    # (列, op, 值)
    ("区县", "eq", "青岛"),
    ("区县", "eq", "0138"),
    ("区县", "eq", "3"),
    ("区县", "eq", "2026-01-05"),
    ("区县", "eq", "abc"),
    ("区县", "ne", "青岛"),
    ("区县", "ne", "出库"),
    ("区县", "contains", "青岛"),
    ("区县", "contains", "分拣,区县"),
    ("区县", "contains", "青,岛"),
    ("区县", "not_contains", "实验室|翻新流程"),
    ("区县", "not_contains", "分拣|区县"),
    ("区县", "in", "青岛,烟台,出库"),
    ("区县", "in", "0138,138"),
    ("区县", "not_in", "出库,调拨"),
    ("区县", "starts_with", "青"),
    ("区县", "ends_with", "库"),
    ("区县", "empty", ""),
    ("区县", "not_empty", ""),
    ("区县", "gt", "5"),
    ("区县", "gte", "2026-01-01"),
    ("区县", "lt", "2026-01-05"),
    ("区县", "lte", "2026-01-05 08:30:00"),
]


def _frame():
    rows = []
    for i, v in enumerate(VALUES):
        rows.append({"序号": i, "区县": v, "备注": VALUES[-1 - i]})
    return pd.DataFrame(rows)


def main():
    df = _frame()
    fails = 0
    for col, op, want in CASES:
        cfg = {"enabled": True, "logic": "and",
               "conditions": [{"column": col, "op": op, "value": want}]}
        old, _ = rf.mask_records(df.to_dict("records"), cfg)
        new, stat = rf.mask_frame(df, cfg)
        same = old == new.tolist()
        n = sum(old)
        print(("  [OK]   " if same else "  [FAIL] ")
              + f"{col} {rf.op_label(op)} {want!r} → 保留 {n} 行")
        if not same:
            fails += 1
            for i, (a, b) in enumerate(zip(old, new.tolist())):
                if a != b:
                    print(f"         第 {i} 行 值={VALUES[i]!r} 老={a} 新={b}")

    # 多条件 + or 逻辑也要一致
    for logic in ("and", "or"):
        cfg = {"enabled": True, "logic": logic, "conditions": [
            {"column": "区县", "op": "eq", "value": "青岛"},
            {"column": "区县", "op": "not_contains", "value": "分拣,区县"},
            {"column": "备注", "op": "not_empty", "value": ""},
        ]}
        old, _ = rf.mask_records(df.to_dict("records"), cfg)
        new, _ = rf.mask_frame(df, cfg)
        same = old == new.tolist()
        print(("  [OK]   " if same else "  [FAIL] ")
              + f"三条件 logic={logic} → 保留 {sum(old)} 行")
        if not same:
            fails += 1

    # 未启用（没条件）：原样全保留
    cfg = {"enabled": True, "logic": "and", "conditions": []}
    new, stat = rf.mask_frame(df, cfg)
    ok = bool(new.all()) and stat["kept"] == len(df)
    print(("  [OK]   " if ok else "  [FAIL] ") + "没条件时全量保留")
    if not ok:
        fails += 1

    print()
    if fails:
        print(f"✘ {fails} 项不一致 —— 预筛提速把判定改坏了，别发包")
        sys.exit(1)
    print("✔ 全部通过：新引擎和逐行引擎逐行一致")


if __name__ == "__main__":
    main()
