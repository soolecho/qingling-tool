# -*- coding: utf-8 -*-
"""模板没有日期格式时，写进去的日期不能变成 46328.47 这种序列值。

背景（2026-11-15）：用户换了一个新模板，数据区是空的、一格日期都没有。
`_pick_style` 的日期样式是从模板**已有日期单元格**学的，学不到就回落到
列样式（General）—— XML 引擎写的是日期序列值，Excel 按 General 显示，
表格里就是一串 46328.4746643519。

这里验证：写日期时自动克隆原样式、只换 numFmt，日期能正常显示；
原有样式不受影响；本来就是日期格式的模板不会被乱改。
"""
import datetime
import os
import sys
import tempfile
import zipfile

sys.path.insert(0, os.getcwd())

import openpyxl
import pandas as pd

import pipeline

FAILED = []


def chk(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name
          + ("" if cond else f"   << {extra}"))
    if not cond:
        FAILED.append(name)


TMP = tempfile.mkdtemp(prefix="datefmt_")


def make_tpl(path, with_date_style=False):
    """表头 + 空数据区；with_date_style=True 时给 B 列一格日期样式。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细"
    ws["A1"] = "装维打卡时间"
    ws["B1"] = "工单编号"
    if with_date_style:                      # 模板里本来就有日期格
        ws["A2"] = datetime.datetime(2026, 1, 1, 8, 0)
        ws["A2"].number_format = "yyyy-mm-dd hh:mm:ss"
        ws["B2"] = "SD-1"
    wb.save(path)
    return path


def run_write(tpl, out):
    df = pd.DataFrame({
        "装维打卡时间": ["2026-11-04 16:53:39.0", "2026-11-05 09:00:00",
                   "-", "2026-11-05"],
        "工单编号": ["SD-851-1", "SD-851-2", "SD-851-3", "SD-851-4"],
    })
    item = {
        "sheet": "明细", "df": df, "header_row": 1, "write_header": True,
        "columns": ["装维打卡时间", "工单编号"], "start_col": "A",
        "formula_cols": [], "text_cols": [], "full_replace": True,
        "formula_template_row": 2,
    }
    logs = []
    pipeline._write_template_xml(tpl, out, [item], logs.append)
    return logs


def main():
    print("1) 空模板（没有日期格式）→ 写日期自动补格式")
    tpl = make_tpl(os.path.join(TMP, "t1.xlsx"))
    out = os.path.join(TMP, "o1.xlsx")
    logs = run_write(tpl, out)
    chk("日志提示补了日期格式",
        any("日期" in x and "补上" in x for x in logs), logs[-3:])
    wb = openpyxl.load_workbook(out)
    ws = wb["明细"]
    chk("A2 是真日期值", isinstance(ws["A2"].value, datetime.datetime),
        ws["A2"].value)
    chk("A2 日期格式", "yyyy" in ws["A2"].number_format.lower(),
        ws["A2"].number_format)
    chk("A3 带时间 → 显示到秒",
        "hh" in ws["A3"].number_format.lower(), ws["A3"].number_format)
    chk("A4 空值仍是 '-' 文本", ws["A4"].value == "-", ws["A4"].value)
    chk("A5 纯日期 → 只到天",
        "hh" not in ws["A5"].number_format.lower(), ws["A5"].number_format)
    chk("B 列文本列没被改格式",
        ws["B2"].number_format.lower() in ("general", "@"),
        ws["B2"].number_format)
    chk("表头样式没动", ws["A1"].number_format.lower() in ("general", "@"),
        ws["A1"].number_format)
    wb.close()

    print("2) styles.xml 结构仍然合法（count 与实际条数一致）")
    with zipfile.ZipFile(out) as z:
        sx = z.read("xl/styles.xml").decode("utf-8")
        bad = z.testzip()
    import re
    m = re.search(r'<numFmts count="(\d+)">(.*?)</numFmts>', sx, re.S)
    if m:
        chk("numFmts count 正确",
            int(m.group(1)) == len(re.findall(r"<numFmt\b", m.group(2))))
    else:
        chk("numFmts 应存在", False, sx[:200])
    m = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', sx, re.S)
    chk("cellXfs count 正确",
        bool(m) and int(m.group(1)) == len(re.findall(r"<xf\b", m.group(2))),
        m.group(1) if m else None)
    chk("zip 完整", bad is None, bad)
    chk("格式串里有 yyyy-mm-dd",
        "yyyy-mm-dd" in sx, sx[:200])

    print("3) 模板本来就有日期格式 → 复用原样式，不重复追加")
    tpl2 = make_tpl(os.path.join(TMP, "t2.xlsx"), with_date_style=True)
    out2 = os.path.join(TMP, "o2.xlsx")
    logs2 = run_write(tpl2, out2)
    wb2 = openpyxl.load_workbook(out2)
    ws2 = wb2["明细"]
    chk("A2 仍是日期", isinstance(ws2["A2"].value, datetime.datetime),
        ws2["A2"].value)
    chk("A2 保留模板格式", "yyyy" in ws2["A2"].number_format.lower(),
        ws2["A2"].number_format)
    chk("A3 也用模板日期格式", "yyyy" in ws2["A3"].number_format.lower(),
        ws2["A3"].number_format)
    chk("没有额外提示补格式",
        not any("补上" in x for x in logs2), [x for x in logs2 if "补上" in x])
    wb2.close()

    print()
    if FAILED:
        print(f"❌ {len(FAILED)} 项没通过：" + "、".join(FAILED))
        return 1
    print("✅ 全部通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
