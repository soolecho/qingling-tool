# -*- coding: utf-8 -*-
"""时间列：文本日期 → 真日期（只认时间格式，账号/小区ID 不许动）。

背景：家客导出的时间列是文本 ``2026-10-12 09:00:00.0``，模板里却是按日期比：

    =IF(B2="红黄单","红黄单",
        IF(AJ2="-","无首约",IF(AJ2<DATE(2026,11,1),"当月需处理","")))

Excel 里「文本 > 数字」恒成立 → 这一列全空 → FILTER 命中 0 行 →
LET 表只剩 #VALUE!。「流程」sheet 里那句「涉及时间的列都改为日期格式」
说的就是这一步，以前得手工做。
"""
import datetime
import os
import sys

sys.path.insert(0, os.getcwd())

import pipeline

FAILED = []


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


def main():
    print("1) 时间格式能被认出来")
    cases = {
        "2026-10-12 09:00:00.0": datetime.datetime(2026, 10, 12, 9),
        "2026-10-12 09:00:00": datetime.datetime(2026, 10, 12, 9),
        "2026-10-12 9:05": datetime.datetime(2026, 10, 12, 9, 5),
        "2026-10-12": datetime.datetime(2026, 10, 12),
        "2026/1/5 18:30:15.123": datetime.datetime(2026, 1, 5, 18, 30, 15, 123000),
        "  2026-10-12 09:00:00  ": datetime.datetime(2026, 10, 12, 9),
    }
    for s, want in cases.items():
        got = pipeline.coerce_datetime(s)
        chk(f"{s!r} → {want}", got == want, got)

    print("2) 非时间列一律不动（账号、小区ID、工单号、占位符）")
    keep = ["-", "", "  ", "13800138000", "20261012", "SD-851-261013-7674-15686",
            "370202001", "3.5", "2026-13-45", "2026-02-30", "abc",
            "2026-10-12 09:00:00.0 备注"]
    for s in keep:
        got = pipeline.coerce_datetime(s)
        chk(f"{s!r} 保持原样", got == s, got)

    print("3) 非字符串原样返回（数字/日期/None 不重复处理）")
    for v in (123, 3.5, None, True, datetime.datetime(2026, 1, 1)):
        chk(f"{v!r} 原样", pipeline.coerce_datetime(v) is v, v)

    print("4) 已经是日期的不会被再转一次")
    dt = datetime.datetime(2026, 10, 12, 9)
    chk("datetime 幂等", pipeline.coerce_datetime(dt) is dt, dt)
    print()

    if FAILED:
        print(f"❌ {len(FAILED)} 项没通过：" + "、".join(FAILED))
        return 1
    print("✅ 全部通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
