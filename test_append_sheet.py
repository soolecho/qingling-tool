# -*- coding: utf-8 -*-
"""同一个 sheet 两张表「接龙」（append）测试。

场景：一个 Sheet 里放两张结构相同的表，第二张的数据直接接在第一张最后
一行下面，表头只写一次，公式列一直延长到最后一行。

为什么要在数据层合并：追加的语义就是 df 上下拼接，拼完还是一条普通写入
配置，xlwings / XML 两个引擎都不用改（改引擎容易出现两套行为不一致）。

跑法：python test_append_sheet.py
"""
import os
import sys
import tempfile

sys.path.insert(0, os.getcwd())

import pandas as pd  # noqa: E402
from openpyxl import Workbook, load_workbook  # noqa: E402

from pipeline import PipelineError, merge_append_items, write_template  # noqa: E402

FAILED = []


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


COLS = ["区县", "工单编号", "装维人员姓名"]
HEADERS = COLS + ["备注", "数量", "日期", "状态"]
FCOL = "H"          # 数据块 A:G 之外的公式列


def make_template(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "汇总"
    for i, c in enumerate(HEADERS, 1):
        ws.cell(row=1, column=i, value=c)
    # 公式列 H：拖到哪行算哪行（相对引用）
    ws["H2"] = "=B2&\"-\"&C2"
    wb.save(path)


def df_of(rows):
    return pd.DataFrame(rows, columns=COLS)


def item(df, append=None, **kw):
    it = {"sheet": "汇总", "df": df, "start_col": "A", "columns": COLS,
          "header_row": 1, "write_header": True, "formula_cols": [FCOL],
          "formula_template_row": None, "text_cols": [],
          "full_replace": True, "overwrite_template": False}
    if append is not None:
        it["append"] = append
    it.update(kw)
    return it


def main():
    tmp = tempfile.mkdtemp(prefix="qlappend_")
    tpl = os.path.join(tmp, "模板.xlsx")
    out = os.path.join(tmp, "成品.xlsx")
    make_template(tpl)

    print("1) 两条写入配置指向同一个 sheet，第二条 append=True")
    a = df_of([["市南", "GD-001", "张三"], ["市北", "GD-002", "李四"],
               ["李沧", "GD-003", "王五"]])
    b = df_of([["城阳", "GD-004", "赵六"], ["即墨", "GD-005", "孙七"]])
    write_template(tpl, out, [item(a), item(b, append=True)],
                   log=lambda *_: None, engine="xml")
    chk("成品生成了", os.path.exists(out), out)

    wb = load_workbook(out)
    ws = wb["汇总"]
    vals = [[c.value for c in row] for row in ws.iter_rows(min_row=1, max_row=7)]
    chk("第 1 行还是表头（只写一次）", vals[0][:3] == COLS, vals[0][:3])
    chk("第 2 行是第一张表首行", vals[1][0] == "市南", vals[1][:3])
    chk("第 4 行是第一张表末行", vals[3][0] == "李沧", vals[3][:3])
    chk("第 5 行紧接着是第二张表首行（没有重复表头）",
        vals[4][0] == "城阳", vals[4][:3])
    chk("第 6 行是第二张表末行", vals[5][0] == "即墨", vals[5][:3])
    chk("第 7 行是空的（没多写）", all(v in (None, "") for v in vals[6]),
        vals[6])

    print("2) 公式列 H 一直延长到最后一行（等于往下拖）")
    h = [ws.cell(row=r, column=8).value for r in range(2, 7)]
    chk("H2..H6 都是公式", all(isinstance(v, str) and v.startswith("=") for v in h), h)
    chk("H5 引用的是第 5 行（接龙后的首行）",
        h[3] and "5" in h[3] and "4" not in h[3], h[3])
    chk("H6 引用的是第 6 行", h[4] and "6" in h[4], h[4])
    wb.close()

    print("3) 追加段的列顺序不同也能对上（按第一条排）")
    out2 = os.path.join(tmp, "成品2.xlsx")
    b2 = pd.DataFrame([["赵六", "城阳", "GD-004"]], columns=["装维人员姓名", "区县", "工单编号"])
    write_template(tpl, out2, [item(a), item(b2, append=True)],
                   log=lambda *_: None, engine="xml")
    wb = load_workbook(out2)
    ws = wb["汇总"]
    row5 = [ws.cell(row=5, column=i).value for i in range(1, 4)]
    chk("按列名对齐后是 城阳/GD-004/赵六", row5 == ["城阳", "GD-004", "赵六"], row5)
    wb.close()

    print("4) 追加段缺列 / 没上一条 要明确报错，不能默默写错")
    try:
        bad = pd.DataFrame([["城阳", "GD-009"]], columns=["区县", "工单编号"])
        write_template(tpl, os.path.join(tmp, "x.xlsx"),
                       [item(a), item(bad, append=True)],
                       log=lambda *_: None, engine="xml")
        chk("缺列时抛 PipelineError", False, "没抛异常")
    except PipelineError as e:
        chk("缺列时抛 PipelineError", "缺少这些列" in str(e), e)

    try:
        write_template(tpl, os.path.join(tmp, "y.xlsx"), [item(b, append=True)],
                       log=lambda *_: None, engine="xml")
        chk("没有上一条时抛 PipelineError", False, "没抛异常")
    except PipelineError as e:
        chk("没有上一条时抛 PipelineError", "上面没有同一 sheet" in str(e), e)

    print("5) 三段接龙（1 替换 + 2 追加）合成一条")
    c = df_of([["胶州", "GD-006", "周八"]])
    merged = merge_append_items([item(a), item(b, append=True),
                                 item(c, append=True)], log=lambda *_: None)
    chk("合并后只剩 1 条写入配置", len(merged) == 1, len(merged))
    chk("行数 3+2+1=6", len(merged[0]["df"]) == 6, len(merged[0]["df"]))
    chk("append 标记不会留在合并结果里", not merged[0].get("append"),
        merged[0].get("append"))

    print()
    if FAILED:
        print(f"✘ {len(FAILED)} 项失败: {FAILED}")
        return 1
    print("✔ 全部通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
